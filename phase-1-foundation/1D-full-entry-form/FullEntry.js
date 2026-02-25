/**
 * ASU Process Engineering Tracker - Full Entry Module
 *
 * Handles dialog display, option loading, validation, and submission logic
 * for the comprehensive Full Entry form (Phase 1D deliverable).
 *
 * Dependencies:
 * - Config.gs (reference data)
 * - DataAccess.gs (createEntry)
 * - IDGenerators.gs (generateActionId)
 * - Utilities.gs (general helpers)
 */
// ============================================
// FORM CONFIGURATION
// ============================================
const FULL_ENTRY_FORM_CONFIG = {
    title: '\uD83D\uDCCB Full Entry - All Fields',
    width: 1020,
    height: 860,
    defaultTargetDays: 7
};
/**
 * Open the Full Entry modal dialog (new entry)
 */
function openFullEntry() {
    // Use template so <?!= ?> placeholders are resolved even in new-mode
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1D-full-entry-form/FullEntryForm');
    template.editMode = false;
    template.actionId = '';
    template.prefillData = null;
    // Ensure all template placeholders have defined values (prevents ReferenceError during template evaluation)
    template.mode = 'new';
    template.zone = '';
    template.openedFromDashboard = false;
    // Performance: precompute dropdown options server-side and inject into HTML to avoid a second RPC.
    try {
        template.bootstrapOptions = getFullEntryOptions();
    }
    catch (e) {
        template.bootstrapOptions = null;
    }
    const html = template.evaluate()
        .setWidth(FULL_ENTRY_FORM_CONFIG.width)
        .setHeight(FULL_ENTRY_FORM_CONFIG.height);
    SpreadsheetApp.getUi().showModalDialog(html, FULL_ENTRY_FORM_CONFIG.title);
}
/**
 * Open the Full Entry modal dialog for NEW entry (alias)
 * Called from MenuSystem.gs
 */
function showFullEntryFormNew() {
    openFullEntry();
}
/**
 * Show Full Entry dialog - unified function for both new and edit modes
 * Called from ZoneDashboards.gs and other modules
 * @param {Object} options - Options object with mode, actionId, row, sheetName
 */
function showFullEntryDialog(options) {
    const opts = options || {};
    const mode = opts.mode || (opts.actionId ? 'edit' : 'new');
    const actionId = opts.actionId || null;
    const isEdit = mode === 'edit' || !!actionId;
    const preferredZone = deriveZoneFromSheetName_(opts.sheetName || '') || opts.zone || null;
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1D-full-entry-form/FullEntryForm');
    template.editMode = isEdit;
    template.actionId = actionId || '';
    const openedFromDashboard = !!(opts.sheetName && String(opts.sheetName).toLowerCase().indexOf('dashboard') >= 0);
    template.openedFromDashboard = openedFromDashboard;
    // Preload edit data when possible to avoid extra round-trips from the client
    if (isEdit && actionId) {
        try {
            // Keep dashboard edits snappy by loading the form immediately, then fetching data client-side.
            template.prefillData = openedFromDashboard ? null : (getIssueDataForEdit(actionId, preferredZone) || null);
        }
        catch (e) {
            template.prefillData = null;
        }
    }
    else {
        template.prefillData = opts.prefillData || null;
    }
    template.mode = mode;
    template.zone = preferredZone || '';
    // Performance: inject dropdown options to avoid an extra google.script.run call from the client.
    // Note: getFullEntryOptions auto-detects zone filtering based on active sheet; we intentionally keep
    // that behavior to avoid unexpectedly restricting plant choices when opened from dashboards.
    try {
        template.bootstrapOptions = getFullEntryOptions();
    }
    catch (e) {
        template.bootstrapOptions = null;
    }
    const html = template.evaluate()
        .setWidth(FULL_ENTRY_FORM_CONFIG.width)
        .setHeight(FULL_ENTRY_FORM_CONFIG.height);
    const title = isEdit && actionId
        ? `Edit Issue: ${actionId}`
        : FULL_ENTRY_FORM_CONFIG.title;
    SpreadsheetApp.getUi().showModalDialog(html, title);
}
/**
 * Get configuration for the Full Entry form
 * Called from HTML form via google.script.run
 * @return {Object} Configuration object
 */
function getFullEntryConfig() {
    return {
        mode: 'new',
        actionId: null,
        lastModified: null,
        currentUser: Session.getActiveUser().getEmail() || 'unknown@asu.com'
    };
}
/**
 * Edit selected row - opens Full Entry form in edit mode
 * Called from MenuSystem.gs
 */
function editSelectedRow() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        SpreadsheetApp.getUi().alert('Please select a row to edit.');
        return;
    }
    const row = range.getRow();
    if (row < 2) {
        SpreadsheetApp.getUi().alert('Please select a data row (not the header).');
        return;
    }
    // Get Action ID from the first column
    const actionId = sheet.getRange(row, 1).getValue();
    if (!actionId) {
        SpreadsheetApp.getUi().alert('No Action ID found in selected row.');
        return;
    }
    // Use the Full Entry form in edit mode to ensure identical layout/format
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1D-full-entry-form/FullEntryForm');
    template.editMode = true;
    template.actionId = actionId;
    // Provide all template placeholders to avoid ReferenceError in HTML
    template.mode = 'edit';
    template.zone = deriveZoneFromSheetName_(sheet.getName()) || '';
    template.openedFromDashboard = String(sheet.getName()).toLowerCase().indexOf('dashboard') >= 0;
    template.prefillData = null; // client will load via getIssueDataForEdit
    const html = template.evaluate()
        .setWidth(FULL_ENTRY_FORM_CONFIG.width)
        .setHeight(FULL_ENTRY_FORM_CONFIG.height);
    SpreadsheetApp.getUi().showModalDialog(html, `Edit Issue: ${actionId}`);
}
/**
 * Get issue data for editing
 * @param {string} actionId - Action ID to load
 * @param {string=} preferredZone - Optional zone hint (East/Central/South/West)
 * @return {Object} Issue data or null
 */
function getIssueDataForEdit(actionId, preferredZone = undefined) {
    try {
        Logger.log('Loading issue for edit: ' + actionId);
        const zoneHint = (preferredZone && String(preferredZone).trim()) ||
            deriveZoneFromSheetName_((SpreadsheetApp.getActiveSheet && SpreadsheetApp.getActiveSheet().getName) ? SpreadsheetApp.getActiveSheet().getName() : '') ||
            deriveZoneFromSheetName_(SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName());
        // Prefer zone tracker sheets first (source of truth for edit)
        let entry = findEntryInZoneSheets_(actionId, zoneHint);
        // Fallback: try DataAccess (may read from Action Tracker)
        if (!entry && typeof getEntryByActionId === 'function') {
            entry = getEntryByActionId(actionId);
        }
        if (!entry) {
            Logger.log('Entry not found for: ' + actionId);
            return null;
        }
        Logger.log('Entry found: ' + JSON.stringify(entry));
        // Parse equipmentType and supportNeeded from Remarks column (AZ)
        // These are stored as: "Equipment: value | Support: value | other remarks"
        var remarks = entry['Remarks'] || entry.remarks || '';
        var parsedEquipmentType = '';
        var parsedSupportNeeded = '';
        if (remarks) {
            var remarkParts = remarks.split(' | ');
            remarkParts.forEach(function (part) {
                if (part.startsWith('Equipment: ')) {
                    parsedEquipmentType = part.replace('Equipment: ', '').trim();
                }
                else if (part.startsWith('Support: ')) {
                    parsedSupportNeeded = part.replace('Support: ', '').trim();
                }
            });
        }
        // Normalize field names to match form field IDs
        // Zone Tracker headers -> Form field names
        const normalized = {
            actionId: entry['Action ID'] || entry.actionId || actionId,
            plant: entry['Plant'] || entry.plant || '',
            zone: entry['Zone'] || entry.zone || entry._zone || '',
            systemTag: entry['System Tag'] || entry.systemTag || '',
            equipmentType: parsedEquipmentType || entry['Equipment Type'] || entry.equipmentType || '',
            category: entry['Category'] || entry.category || '',
            subCategory: entry['Sub-Category'] || entry.subCategory || '',
            productionImpact: entry['Production Impact'] || entry.productionImpact || '',
            issueDescription: entry['Issue Description'] || entry.issueDescription || '',
            immediateAction: entry['Immediate Action'] || entry.immediateAction || '',
            correctiveAction: entry['Corrective Action'] || entry.correctiveAction || '',
            responsible: entry['Responsible'] || entry.responsible || '',
            priority: entry['Priority'] || entry.priority || '',
            targetDate: entry['Target Date'] || entry.targetDate || '',
            status: entry['Status'] || entry.status || '',
            percentComplete: entry['% Complete'] || entry.percentComplete || '',
            completionDate: entry['Completion Date'] || entry.completionDate || '',
            woNumber: entry['WO Number'] || entry.woNumber || '',
            woStatus: entry['WO Status'] || entry.woStatus || '',
            woFollowupDate: entry['WO Follow-up Date'] || entry.woFollowupDate || '',
            mocRequired: entry['MOC Required'] || entry.mocRequired || '',
            mocSapNumber: entry['MOC SAP#'] || entry.mocSapNumber || '',
            mocStatus: entry['MOC Status'] || entry.mocStatus || '',
            mocFollowupDate: entry['MOC Follow-up Date'] || entry.mocFollowupDate || '',
            roccSupport: entry['ROCC Support'] || entry.roccSupport || '',
            supportNeeded: parsedSupportNeeded || entry['Support Needed'] || entry.supportNeeded || '',
            roccNotes: entry['Operator Notes'] || entry.roccNotes || '',
            rootCause: entry['Root Cause'] || entry.rootCause || '',
            actualCost: entry['Actual Cost'] || entry.actualCost || '',
            lessonsLearned: entry['Lessons Learned'] || entry.lessonsLearned || '',
            prodLossHours: entry['Downtime Hours'] || entry['Production Loss Hours'] || entry.prodLossHours || 0,
            prodLossValue: entry['Production Loss'] || entry['Production Loss Value'] || entry.prodLossValue || 0,
            daysOpen: entry['Days Open'] || entry.daysOpen || '',
            notes: entry['Notes'] || entry.notes || '',
            dateEntered: entry['Date Entered'] || entry.dateEntered || '',
            enteredBy: entry['Entered By'] || entry.enteredBy || '',
            dateModified: entry['Date Modified'] || entry.dateModified || '',
            // Internal tracking
            _rowIndex: entry._rowIndex,
            _sheetName: entry._sheetName,
            _zone: entry._zone
        };
        Logger.log('Normalized entry: ' + JSON.stringify(normalized));
        return normalized;
    }
    catch (error) {
        Logger.log('Error loading issue for edit: ' + error.toString());
        return null;
    }
}
/**
 * Fallback lookup: scan zone tracker sheets for the action ID
 * @param {string} actionId
 * @return {Object|null}
 */
function findEntryInZoneSheets_(actionId, preferredZone = undefined) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const allZoneSheets = [
            CONFIG.SHEET_NAMES.EAST_ZONE,
            CONFIG.SHEET_NAMES.CENTRAL_ZONE,
            CONFIG.SHEET_NAMES.SOUTH_ZONE,
            CONFIG.SHEET_NAMES.WEST_ZONE
        ].filter(Boolean);
        // Re-order so the preferred zone (if provided) is searched first
        const zone = String(preferredZone || '').trim();
        const preferred = zone ? [zone + ' Zone Tracker'] : [];
        // If we have a strong zone hint, search that tracker first and only fall back if it doesn't exist.
        const zoneSheets = preferred.concat(allZoneSheets).filter((v, i, arr) => v && arr.indexOf(v) === i);
        for (const sheetName of zoneSheets) {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet)
                continue;
            const lastRow = sheet.getLastRow();
            const lastCol = sheet.getLastColumn();
            if (lastRow < 2 || lastCol < 1)
                continue;
            const idToFind = String(actionId || '').trim();
            if (!idToFind)
                continue;
            // Read headers once, then trim trailing empty header columns to avoid huge reads.
            const headersAll = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
            const headerColCount = getLastNonEmptyHeaderColForFullEntry_(headersAll);
            const headers = headersAll.slice(0, headerColCount);
            // Find the Action ID in column A without reading the whole sheet.
            // matchEntireCell(false) handles hidden whitespace / formatting differences; we validate after.
            const idRange = sheet.getRange(2, 1, lastRow - 1, 1);
            const finder = idRange
                .createTextFinder(idToFind)
                .matchCase(false)
                .matchEntireCell(false);
            let match = finder.findNext();
            while (match) {
                const rowIndex = match.getRow();
                const cellVal = String(sheet.getRange(rowIndex, 1).getDisplayValue() || '').trim();
                if (cellVal === idToFind) {
                    const row = sheet.getRange(rowIndex, 1, 1, headerColCount).getValues()[0] || [];
                    const raw = {};
                    headers.forEach((h, idx) => {
                        raw[h] = row[idx];
                    });
                    raw._rowIndex = rowIndex;
                    raw._sheetName = sheetName;
                    raw._zone = raw['Zone'] || zone || '';
                    return normalizeEntryForForm_(raw);
                }
                match = finder.findNext();
            }
            // No match in this sheet; continue to next candidate
        }
    }
    catch (err) {
        Logger.log('findEntryInZoneSheets_ error: ' + err);
    }
    return null;
}
/**
 * Find last non-empty header column (1-based index)
 * Keeps lookups fast even if the sheet has far-right formatting.
 * @param {Array} headers
 * @return {number}
 */
function getLastNonEmptyHeaderColForFullEntry_(headers) {
    if (!headers || !Array.isArray(headers))
        return 1;
    for (let i = headers.length - 1; i >= 0; i--) {
        const h = headers[i];
        if (h !== null && h !== undefined && String(h).trim() !== '') {
            return i + 1;
        }
    }
    return 1;
}
// ============================================
// QUICK EDIT FUNCTIONS
// ============================================
/**
 * Quick set status to Open
 */
function quickSetStatusOpen() {
    quickSetSelectedRowValue('Status', 'Open');
}
/**
 * Quick set status to In Progress
 */
function quickSetStatusInProgress() {
    quickSetSelectedRowValue('Status', 'In Progress');
}
/**
 * Quick set status to Pending Verification
 */
function quickSetStatusPending() {
    quickSetSelectedRowValue('Status', 'Pending Verification');
}
/**
 * Quick set status to Complete
 */
function quickSetStatusComplete() {
    quickSetSelectedRowValue('Status', 'Complete');
    // Also set completion date and clear overdue flag
    const sheet = SpreadsheetApp.getActiveSheet();
    const row = sheet.getActiveRange()?.getRow();
    if (row && row >= 2) {
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        // Set completion date
        const completionCol = headers.indexOf('Completion Date');
        if (completionCol >= 0) {
            sheet.getRange(row, completionCol + 1).setValue(new Date());
        }
        // Clear overdue flag (item is no longer overdue when closed)
        const overdueCol = headers.indexOf('Overdue Flag');
        if (overdueCol >= 0) {
            sheet.getRange(row, overdueCol + 1).setValue('');
        }
        // Update Date Modified
        const modifiedCol = headers.indexOf('Date Modified');
        if (modifiedCol >= 0) {
            sheet.getRange(row, modifiedCol + 1).setValue(new Date());
        }
        // Sync to Action Tracker if this is a Zone Tracker sheet
        try {
            const actionIdCol = headers.indexOf('Action ID');
            if (actionIdCol >= 0) {
                const actionId = sheet.getRange(row, actionIdCol + 1).getValue();
                if (actionId && typeof upsertActionTrackerFromZoneRow_ === 'function') {
                    const rowValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
                    const headerIndex = {};
                    headers.forEach((h, i) => { if (h) headerIndex[h] = i; });
                    upsertActionTrackerFromZoneRow_(headers, rowValues, '');
                }
            }
        } catch (e) {
            // Non-fatal: sync error shouldn't break the quick set
            console.log('Quick set sync error:', e);
        }
    }
}
// Backward compatibility alias
function quickSetStatusClosed() {
    quickSetStatusComplete();
}
/**
 * Quick set priority to High
 */
function quickSetPriorityHigh() {
    quickSetSelectedRowValue('Priority', 'High');
}
/**
 * Quick set priority to Medium
 */
function quickSetPriorityMedium() {
    quickSetSelectedRowValue('Priority', 'Medium');
}
/**
 * Quick set priority to Low
 */
function quickSetPriorityLow() {
    quickSetSelectedRowValue('Priority', 'Low');
}
/**
 * Helper function to set a value in the selected row
 * @param {string} columnName - Name of the column to update
 * @param {*} value - Value to set
 */
function quickSetSelectedRowValue(columnName, value) {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        SpreadsheetApp.getUi().alert('Please select a row first.');
        return;
    }
    const row = range.getRow();
    if (row < 2) {
        SpreadsheetApp.getUi().alert('Please select a data row (not the header).');
        return;
    }
    // Find the column by name
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const colIndex = headers.indexOf(columnName);
    if (colIndex < 0) {
        SpreadsheetApp.getUi().alert(`Column "${columnName}" not found.`);
        return;
    }
    // Set the value
    sheet.getRange(row, colIndex + 1).setValue(value);
    // Update Date Modified if column exists
    const modifiedCol = headers.indexOf('Date Modified');
    if (modifiedCol >= 0) {
        sheet.getRange(row, modifiedCol + 1).setValue(new Date());
    }
    SpreadsheetApp.getActiveSpreadsheet().toast(`${columnName} set to "${value}"`, 'Updated', 2);
}
/**
 * Copy the Action ID of the selected row to clipboard
 */
function copySelectedActionId() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        SpreadsheetApp.getUi().alert('Please select a row first.');
        return;
    }
    const row = range.getRow();
    if (row < 2) {
        SpreadsheetApp.getUi().alert('Please select a data row (not the header).');
        return;
    }
    // Get Action ID from the first column
    const actionId = sheet.getRange(row, 1).getValue();
    if (!actionId) {
        SpreadsheetApp.getUi().alert('No Action ID found in selected row.');
        return;
    }
    // Show the Action ID in a dialog (user can copy from there)
    const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial; padding: 20px; text-align: center; }
      .action-id { 
        font-size: 18px; 
        font-weight: bold; 
        color: #006272;
        padding: 15px;
        background: #f5f5f5;
        border-radius: 5px;
        margin: 15px 0;
        user-select: all;
      }
      p { color: #666; }
    </style>
    <p>Action ID:</p>
    <div class="action-id" id="actionId">${actionId}</div>
    <p>Select and copy (Ctrl+C / Cmd+C)</p>
    <script>
      // Auto-select the text
      document.getElementById('actionId').focus();
      const range = document.createRange();
      range.selectNodeContents(document.getElementById('actionId'));
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
    </script>
  `)
        .setWidth(300)
        .setHeight(200);
    SpreadsheetApp.getUi().showModalDialog(html, 'Copy Action ID');
}
// ============================================
// OPTION LOADING
// ============================================
/**
 * Detect zone from current active sheet name for Full Entry form
 * Delegates to shared utility in Config.gs
 * @return {Object} { zone: string|null, filterByZone: boolean }
 */
function detectZoneFromActiveSheetForFullEntry() {
    // Use shared utility from Config.gs
    return detectZoneFromActiveSheet();
}
/**
 * Provide dropdown options to the Full Entry form
 * @return {Object}
 */
function getFullEntryOptions() {
    try {
        // Detect zone from active sheet
        const detected = detectZoneFromActiveSheetForFullEntry();
        const zone = detected && detected.zone ? String(detected.zone) : '';
        const filterByZone = !!(detected && detected.filterByZone);
        const cacheKey = `fullEntryOptions:${zone || 'ALL'}:${filterByZone ? 'Z' : 'ALL'}`;
        const compute = () => {
            let plantOptions;
            if (filterByZone && zone) {
                // Zone tracker sheet - only show plants for that zone
                plantOptions = getPlantsInZone(zone) || [];
                if (plantOptions.length === 0) {
                    // Fallback if zone lookup fails
                    plantOptions = getActivePlantNames();
                }
            }
            else {
                // Action Tracker, Meeting Log, etc. - show all plants
                plantOptions = getActivePlantNames();
            }
            // Flatten equipment-related subtypes for the (optional) Equipment Type dropdown
            // (Avoid pulling in non-equipment subcategories like Process/Quality/etc.)
            let equipmentTypes = [];
            try {
                const subCats = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SUB_CATEGORIES) ? CONFIG.SUB_CATEGORIES : {};
                const equipmentCategoryKeys = [
                    // Legacy equipment-related categories
                    'Equipment',
                    'Instrumentation',
                    'Valve',
                    // Taxonomy categories
                    'Auxiliary Systems',
                    'Cryogenic Systems',
                    'Rotating Equipment',
                    'Safety Systems',
                    'Stationary Equipment'
                ];
                const set = new Set();
                equipmentCategoryKeys.forEach((key) => {
                    const list = (subCats && subCats[key]) ? subCats[key] : [];
                    if (!Array.isArray(list))
                        return;
                    list.filter(Boolean).forEach((v) => set.add(String(v)));
                });
                equipmentTypes = Array.from(set).sort();
            }
            catch (_) {
                equipmentTypes = [];
            }
            return {
                plants: plantOptions,
                categories: CONFIG.CATEGORIES || [],
                subCategories: CONFIG.SUB_CATEGORIES || {},
                equipmentTypes: equipmentTypes,
                productionImpact: CONFIG.PRODUCTION_IMPACTS || [],
                responsible: CONFIG.RESPONSIBLE_PARTIES || [],
                priorities: CONFIG.PRIORITIES || ['Critical', 'High', 'Medium', 'Low'],
                statuses: CONFIG.STATUSES || ['Open', 'In Progress', 'Pending Parts', 'Pending Approval', 'Pending Outage', 'On Hold', 'Complete', 'Cancelled'],
                sourceCodes: (typeof SOURCE_TYPES !== 'undefined' && SOURCE_TYPES)
                    ? Object.keys(SOURCE_TYPES).sort().map(function(code) {
                        return { code: code, name: SOURCE_TYPES[code].name };
                      })
                    : [{ code: 'BW', name: 'Biweekly Meeting' }],
                defaultSource: (typeof DEFAULT_SOURCE !== 'undefined' && DEFAULT_SOURCE) ? DEFAULT_SOURCE : 'BW'
            };
        };
        try {
            if (typeof getOrCache === 'function') {
                return getOrCache(cacheKey, compute, 300);
            }
        }
        catch (e) { }
        return compute();
    }
    catch (error) {
        logError('getFullEntryOptions', error);
        throw error;
    }
}
/**
 * Prompt for status and set on selected row
 */
function quickStatusPrompt() {
    const ui = SpreadsheetApp.getUi();
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        ui.alert('Please select a row first.');
        return;
    }
    const row = range.getRow();
    if (row < 2) {
        ui.alert('Please select a data row (not the header).');
        return;
    }
    const validStatuses = STATUSES || ['Open', 'In Progress', 'Pending Parts', 'Pending Approval', 'Pending Outage', 'On Hold', 'Complete', 'Cancelled'];
    const response = ui.prompt('Set Status', 'Enter status (' + validStatuses.join(', ') + '):', ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() !== ui.Button.OK)
        return;
    const value = response.getResponseText().trim();
    if (!validStatuses.includes(value)) {
        ui.alert('Invalid status. Use one of: ' + validStatuses.join(', '));
        return;
    }
    quickSetSelectedRowValue('Status', value);
}
/**
 * Quick status update by Action ID
 * Shows dropdowns for Action ID and Status selection
 */
function quickStatusUpdateByActionId() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const activeSheet = ss.getActiveSheet();
    const sheetName = activeSheet.getName();
    // Check if we're on a Zone Tracker
    const zoneSheetNames = ['East Zone Tracker', 'Central Zone Tracker', 'South Zone Tracker', 'West Zone Tracker'];
    let actionIds = [];
    let targetSheet = activeSheet;
    if (zoneSheetNames.includes(sheetName)) {
        // Get Action IDs from current zone tracker
        const lastRow = activeSheet.getLastRow();
        if (lastRow > 1) {
            const idRange = activeSheet.getRange(2, 1, lastRow - 1, 1);
            actionIds = idRange.getValues().flat().filter(id => id && id.toString().trim() !== '');
        }
    }
    else {
        // Show all zones or prompt user
        ui.alert('Please navigate to a Zone Tracker sheet (East, Central, South, or West) first.');
        return;
    }
    if (actionIds.length === 0) {
        ui.alert('No Action IDs found in this zone tracker.');
        return;
    }
    // Create HTML dropdown for Action ID selection
    const actionIdHtml = `
    <!DOCTYPE html>
    <html>
    <head>
      <base target="_top">
      <style>
        body { font-family: Arial, sans-serif; padding: 20px; }
        .form-group { margin-bottom: 15px; }
        label { display: block; margin-bottom: 5px; font-weight: bold; }
        select { width: 100%; padding: 8px; font-size: 14px; border: 1px solid #ccc; border-radius: 4px; }
        .buttons { margin-top: 20px; text-align: right; }
        button { padding: 10px 20px; margin-left: 10px; cursor: pointer; border: none; border-radius: 4px; }
        .primary { background: #006272; color: white; }
        .secondary { background: #e0e0e0; }
      </style>
    </head>
    <body>
      <div class="form-group">
        <label>Select Action ID:</label>
        <select id="actionId">
          <option value="">-- Select --</option>
          ${actionIds.map(id => '<option value="' + id + '">' + id + '</option>').join('')}
        </select>
      </div>
      <div class="form-group">
        <label>New Status:</label>
        <select id="status">
          <option value="">-- Select --</option>
          <option value="Open">Open</option>
          <option value="In Progress">In Progress</option>
          <option value="Pending Parts">Pending Parts</option>
          <option value="Pending Approval">Pending Approval</option>
          <option value="Pending Outage">Pending Outage</option>
          <option value="On Hold">On Hold</option>
          <option value="Complete">Complete</option>
          <option value="Cancelled">Cancelled</option>
        </select>
      </div>
      <div class="buttons">
        <button type="button" class="secondary" onclick="google.script.host.close()">Cancel</button>
        <button type="button" class="primary" onclick="submitStatus()">Update Status</button>
      </div>
      <script>
        function submitStatus() {
          const actionId = document.getElementById('actionId').value;
          const status = document.getElementById('status').value;
          if (!actionId) { alert('Please select an Action ID'); return; }
          if (!status) { alert('Please select a status'); return; }

          // If status is "Cancelled", open the cancel popup instead
          if (status === 'Cancelled') {
            google.script.run.showCancelActionPopupWithActionId(actionId);
            google.script.host.close();
            return;
          }

          // Disable button to prevent double-click
          const btn = document.querySelector('.primary');
          btn.disabled = true;
          btn.textContent = 'Updating...';

          google.script.run
            .withSuccessHandler(function(result) {
              if (result.success) {
                google.script.host.close(); // Just close, no alert
              } else {
                alert('Error: ' + result.error);
                btn.disabled = false;
                btn.textContent = 'Update Status';
              }
            })
            .withFailureHandler(function(err) {
              alert('Error: ' + err.message);
              btn.disabled = false;
              btn.textContent = 'Update Status';
            })
            .updateStatusByActionId(actionId, status);
        }
      </script>
    </body>
    </html>
  `;
    const htmlOutput = HtmlService.createHtmlOutput(actionIdHtml)
        .setWidth(350)
        .setHeight(250);
    ui.showModalDialog(htmlOutput, '⚡ Quick Status Update');
}
/**
 * Update status for a specific Action ID
 * @param {string} actionId - The Action ID to update
 * @param {string} newStatus - The new status value
 * @return {Object} Result object with success flag
 */
function updateStatusByActionId(actionId, newStatus) {
    try {
        Logger.log('updateStatusByActionId: ' + actionId + ' -> ' + newStatus);
        // Find the entry
        const entry = findEntryInZoneSheets_(actionId) || null;
        if (!entry) {
            return { success: false, error: 'Action ID not found: ' + actionId };
        }
        // Get the zone sheet
        const zone = entry._zone || entry.zone || getZoneFromPlant(entry.plant || '');
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheetName = entry._sheetName || (zone + ' Zone Tracker');
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            return { success: false, error: 'Zone sheet not found: ' + sheetName };
        }
        // Find the row
        const rowIndex = entry._rowIndex;
        if (!rowIndex || rowIndex < 2) {
            return { success: false, error: 'Invalid row index for Action ID: ' + actionId };
        }
        // Find status column (P = 16)
        const statusColIndex = 16; // Column P
        // Update the status
        sheet.getRange(rowIndex, statusColIndex).setValue(newStatus);
        // Update Date Modified (Column AE = 31)
        sheet.getRange(rowIndex, 31).setValue(new Date());
        // If Complete, set completion date (Column R = 18)
        if (newStatus === 'Complete') {
            sheet.getRange(rowIndex, 18).setValue(new Date());
            sheet.getRange(rowIndex, 17).setValue(100); // % Complete = 100
            // Show RCA popup after a short delay
            Utilities.sleep(500);
            if (typeof showSimpleRcaPopup === 'function') {
                showSimpleRcaPopup(actionId, sheet.getName(), rowIndex);
            }
        }
        Logger.log('Status updated successfully for ' + actionId);
        return { success: true, actionId: actionId, newStatus: newStatus };
    }
    catch (error) {
        Logger.log('Error in updateStatusByActionId: ' + error.toString());
        return { success: false, error: error.message };
    }
}
/**
 * Open Cancel Action Item popup dialog
 */
function showCancelActionPopup() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.prompt('Cancel Action Item', 'Enter an Action ID to cancel (e.g., BOZR-BW-25-001):', ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() !== ui.Button.OK)
        return;
    const actionId = response.getResponseText().trim();
    if (!actionId) {
        ui.alert('No Action ID provided.');
        return;
    }
    showCancelActionPopupWithActionId(actionId);
}
/**
 * Open Cancel Action Item popup dialog with pre-filled Action ID
 * @param {string} actionId - The Action ID to cancel
 */
function showCancelActionPopupWithActionId(actionId) {
    const ui = SpreadsheetApp.getUi();
    // Find the entry to get issue description
    const entry = findEntryInZoneSheets_(actionId);
    if (!entry) {
        ui.alert('Action ID not found: ' + actionId);
        return;
    }
    const issueDescription = entry.issue_description || entry.issueDescription || 'N/A';
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1I-core-modules/CancelActionPopup');
    template.actionId = actionId;
    template.issueDescription = issueDescription;
    const html = template.evaluate()
        .setWidth(650)
        .setHeight(500);
    ui.showModalDialog(html, `Cancel Action Item: ${actionId}`);
}
/**
 * Cancel action item with reason and archive it
 * @param {Object} cancelData - Contains actionId and cancelReason
 * @returns {Object} - Result object with success flag
 */
function cancelActionItemWithReason(cancelData) {
    try {
        Logger.log('cancelActionItemWithReason: ' + JSON.stringify(cancelData));
        const actionId = cancelData.actionId;
        const cancelReason = cancelData.cancelReason;
        if (!actionId || !cancelReason) {
            return { success: false, error: 'Action ID and cancellation reason are required' };
        }
        // Find the entry
        const entry = findEntryInZoneSheets_(actionId);
        if (!entry) {
            return { success: false, error: 'Action ID not found: ' + actionId };
        }
        // Get the zone sheet
        const zone = entry._zone || entry.zone || getZoneFromPlant(entry.plant || '');
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheetName = entry._sheetName || (zone + ' Zone Tracker');
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            return { success: false, error: 'Zone sheet not found: ' + sheetName };
        }
        // Find the row
        const rowIndex = entry._rowIndex;
        if (!rowIndex || rowIndex < 2) {
            return { success: false, error: 'Invalid row index for Action ID: ' + actionId };
        }
        // Update Status to "Cancelled" (Column P = 16)
        sheet.getRange(rowIndex, 16).setValue('Cancelled');
        // Update Date Modified (Column AE = 31)
        sheet.getRange(rowIndex, 31).setValue(new Date());
        // Set Closed Date (Column BB = 54)
        sheet.getRange(rowIndex, 54).setValue(new Date());
        // Add cancellation reason to Engineering Notes or a notes field
        // Engineering Notes is typically a later column - let's append to existing notes
        const notesCol = 52; // Column AZ (Engineering Notes)
        const currentNotes = sheet.getRange(rowIndex, notesCol).getValue() || '';
        const cancelNote = `[CANCELLED ${new Date().toLocaleDateString()}]: ${cancelReason}`;
        const updatedNotes = currentNotes ? currentNotes + '\n' + cancelNote : cancelNote;
        sheet.getRange(rowIndex, notesCol).setValue(updatedNotes);
        Logger.log('Action item cancelled successfully: ' + actionId);
        return { success: true, actionId: actionId, cancelReason: cancelReason };
    }
    catch (error) {
        Logger.log('Error in cancelActionItemWithReason: ' + error.toString());
        return { success: false, error: error.message };
    }
}
/**
 * Prompt for an Action ID and open full entry form in edit mode
 */
function editByActionIdPrompt() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.prompt('Edit by Action ID', 'Enter an Action ID (e.g., BOZR-BW25012-1):', ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() !== ui.Button.OK)
        return;
    const actionId = response.getResponseText().trim();
    if (!actionId) {
        ui.alert('No Action ID provided.');
        return;
    }
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1D-full-entry-form/FullEntryForm');
    template.editMode = true;
    template.actionId = actionId;
    const html = template.evaluate()
        .setWidth(FULL_ENTRY_FORM_CONFIG.width)
        .setHeight(FULL_ENTRY_FORM_CONFIG.height);
    ui.showModalDialog(html, `Edit Issue: ${actionId}`);
}
/**
 * Open edit dialog by selecting from current Zone Tracker Action IDs
 */
function editByActionIdFromZone() {
    const ui = SpreadsheetApp.getUi();
    const sheet = SpreadsheetApp.getActiveSheet();
    const sheetName = sheet.getName();
    // Only allow when on a Zone Tracker sheet
    const validZones = [
        CONFIG.SHEET_NAMES.EAST_ZONE,
        CONFIG.SHEET_NAMES.CENTRAL_ZONE,
        CONFIG.SHEET_NAMES.SOUTH_ZONE,
        CONFIG.SHEET_NAMES.WEST_ZONE
    ];
    if (!validZones.includes(sheetName)) {
        ui.alert('Please run this from a Zone Tracker sheet to list its Action IDs.');
        return;
    }
    const actionIds = getActionIdsForActiveZone();
    if (!actionIds || actionIds.length === 0) {
        ui.alert('No Action IDs found on this zone tracker.');
        return;
    }
    // Build a simple HTML dialog with a dropdown of action IDs
    const optionsHtml = actionIds.map(item => `<option value="${item.actionId}">${item.actionId}</option>`).join('');
    const htmlContent = `
    <div style="font-family: Arial, sans-serif; padding: 12px; width: 360px;">
      <h3 style="margin: 0 0 8px 0;">Edit by Action ID</h3>
      <p style="margin: 0 0 12px 0; color: #555;">Select an Action ID from this zone tracker.</p>
      <select id="actionSelect" style="width:100%; padding:6px 8px; font-size:13px; margin-bottom:12px;">
        ${optionsHtml}
      </select>
      <div style="text-align: right;">
        <button onclick="google.script.host.close()" style="margin-right:8px;">Cancel</button>
        <button onclick="submitEdit()" style="background:#006272;color:white;border:none;padding:6px 12px;">Edit</button>
      </div>
    </div>
    <script>
      function submitEdit() {
        const btn = event?.target || null;
        if (btn) { btn.disabled = true; btn.textContent = 'Opening...'; }
        const val = (document.getElementById('actionSelect').value || '').trim();
        if (!val) { if (btn) { btn.disabled = false; btn.textContent = 'Edit'; } return; }
        google.script.run
          .withSuccessHandler(function(){ google.script.host.close(); })
          .withFailureHandler(function(err){
            alert('Failed to open edit form: ' + (err && err.message ? err.message : err));
            if (btn) { btn.disabled = false; btn.textContent = 'Edit'; }
          })
          .openFullEntryEdit(val);
      }
    </script>
  `;
    ui.showModalDialog(HtmlService.createHtmlOutput(htmlContent).setWidth(420).setHeight(240), 'Edit by Action ID');
}
/**
 * Helper to open the full entry form in edit mode for a given Action ID
 * @param {string} actionId
 */
function openFullEntryEdit(actionId) {
    if (!actionId)
        return;
    // Try to fetch entry directly; if not found via DataAccess fallback to search current zone sheet list
    let entry = getIssueDataForEdit(actionId);
    if (!entry) {
        const list = getActionIdsForActiveZone();
        const found = list.find(item => item.actionId === actionId);
        if (found) {
            // Build minimal entry object from row values/header for fallback
            const normalized = {};
            for (let i = 0; i < found.headers.length; i++) {
                normalized[found.headers[i]] = found.values[i];
            }
            normalized._rowIndex = found.rowIndex;
            normalized._sheetName = found.sheetName;
            normalized.actionId = actionId;
            entry = normalizeEntryForForm_(normalized);
        }
    }
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1D-full-entry-form/FullEntryForm');
    template.editMode = true;
    template.actionId = actionId;
    template.prefillData = entry || null;
    // Ensure template placeholders exist to avoid ReferenceError in HTML
    template.mode = 'edit';
    template.zone = (entry && entry.zone) || '';
    template.openedFromDashboard = false;
    const html = template.evaluate()
        .setWidth(FULL_ENTRY_FORM_CONFIG.width)
        .setHeight(FULL_ENTRY_FORM_CONFIG.height);
    SpreadsheetApp.getUi().showModalDialog(html, `Edit Issue: ${actionId}`);
}
/**
 * Get all Action IDs from the active Zone Tracker sheet (column A, rows >=2)
 * @return {Array<Object>} Array of {actionId, rowIndex, sheetName, values, headers}
 */
function getActionIdsForActiveZone() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const sheetName = sheet.getName();
    const validZones = [
        CONFIG.SHEET_NAMES.EAST_ZONE,
        CONFIG.SHEET_NAMES.CENTRAL_ZONE,
        CONFIG.SHEET_NAMES.SOUTH_ZONE,
        CONFIG.SHEET_NAMES.WEST_ZONE
    ];
    if (!validZones.includes(sheetName))
        return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return [];
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const entries = [];
    for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const actionId = row[0];
        if (!actionId)
            continue;
        entries.push({
            actionId: actionId,
            rowIndex: i + 2,
            sheetName: sheetName,
            values: row,
            headers: headers
        });
    }
    return entries;
}
/**
 * Normalize raw row data (headers->values) into form-compatible field names
 * @param {Object} raw - Object with header names as keys
 * @return {Object} Normalized object with form field IDs
 */
function normalizeEntryForForm_(raw) {
    // Parse MOC Required from Remarks if stored there (legacy support)
    const remarks = raw['Remarks'] || raw.remarks || '';
    let mocRequired = '';
    if (remarks) {
        const mocRequiredMatch = remarks.match(/MOC Required:\s*([^|]+)/);
        if (mocRequiredMatch) mocRequired = mocRequiredMatch[1].trim();
    }
    return {
        // Identification / audit (1-3)
        actionId: raw['Action ID'] || raw.actionId || '',
        dateEntered: raw['Date Entered'] || raw.dateEntered || '',
        enteredBy: raw['Entered By'] || raw.enteredBy || '',
        // Location (4-7)
        plant: raw['Plant'] || raw.plant || '',
        zone: raw['Zone'] || raw.zone || raw._zone || '',
        systemTag: raw['System Tag'] || raw.systemTag || '',
        equipmentType: raw['Equipment Type'] || raw.equipmentType || '',
        // Classification (8-10)
        category: raw['Category'] || raw.category || '',
        subCategory: raw['Sub-Category'] || raw.subCategory || '',
        productionImpact: raw['Production Impact'] || raw.productionImpact || '',
        // Description / actions (11-13)
        issueDescription: raw['Issue Description'] || raw.issueDescription || '',
        immediateAction: raw['Immediate Action'] || raw.immediateAction || '',
        correctiveAction: raw['Corrective Action'] || raw.correctiveAction || '',
        // Ownership / tracking (14-19)
        responsible: raw['Responsible'] || raw.responsible || '',
        priority: raw['Priority'] || raw.priority || '',
        targetDate: raw['Target Date'] || raw.targetDate || '',
        status: raw['Status'] || raw.status || '',
        percentComplete: raw['% Complete'] || raw.percentComplete || '',
        completionDate: raw['Completion Date'] || raw.completionDate || '',
        // Work Order (20-22)
        woNumber: raw['WO Number'] || raw.woNumber || '',
        woStatus: raw['WO Status'] || raw.woStatus || '',
        woFollowupDate: raw['WO Follow-up Date'] || raw.woFollowupDate || '',
        // MOC (23-25)
        mocSapNumber: raw['MOC SAP#'] || raw.mocSapNumber || '',
        mocStatus: raw['MOC Status'] || raw.mocStatus || '',
        mocFollowupDate: raw['MOC Follow-up Date'] || raw.mocFollowupDate || '',
        // RCA / closeout (26-28)
        rootCause: raw['Root Cause'] || raw.rootCause || '',
        actualCost: raw['Actual Cost'] || raw.actualCost || '',
        lessonsLearned: raw['Lessons Learned'] || raw.lessonsLearned || '',
        // Calculated / flags (29-30)
        daysOpen: raw['Days Open'] || raw.daysOpen || '',
        overdueFlag: raw['Overdue Flag'] || raw.overdueFlag || '',
        // Notes / timestamps (31-32)
        notes: raw['Notes'] || raw.notes || '',
        dateModified: raw['Date Modified'] || raw.dateModified || '',
        // Extended fields (33-52)
        mocLink: raw['MOC Link'] || raw.mocLink || '',
        rcaRequired: raw['RCA Required'] || raw.rcaRequired || '',
        rcaType: raw['RCA Type'] || raw.rcaType || '',
        contributingFactors: raw['Contributing Factors'] || raw.contributingFactors || '',
        roccSupport: raw['ROCC Support'] || raw.roccSupport || '',
        supportNeeded: raw['Support Needed'] || raw.supportNeeded || '',
        roccNotes: raw['Operator Notes'] || raw.roccNotes || '',
        roccStatus: raw['ROCC Status'] || raw.roccStatus || '',
        estimatedCost: raw['Estimated Cost'] || raw.estimatedCost || 0,
        costBenefit: raw['Cost Benefit'] || raw.costBenefit || '',
        downtimeHours: raw['Downtime Hours'] || raw.downtimeHours || 0,
        productionLoss: raw['Production Loss'] || raw.productionLoss || 0,
        timelineHistory: raw['Timeline/History'] || raw.timelineHistory || '',
        relatedIssues: raw['Related Issues'] || raw.relatedIssues || '',
        escalationLevel: raw['Escalation Level'] || raw.escalationLevel || '',
        productionRisk: raw['Production Risk'] || raw.productionRisk || raw['Safety Risk'] || raw.safetyRisk || '',
        meetingDate: raw['Meeting Date'] || raw.meetingDate || '',
        preventiveAction: raw['Preventive Action'] || raw.preventiveAction || '',
        closedDate: raw['Closed Date'] || raw.closedDate || '',
        // MOC Required parsed from Remarks (legacy support)
        mocRequired: mocRequired || raw.mocRequired || '',
        // Legacy aliases for backward compatibility
        prodLossHours: raw['Downtime Hours'] || raw.downtimeHours || raw.prodLossHours || 0,
        prodLossValue: raw['Production Loss'] || raw.productionLoss || raw.prodLossValue || 0,
        safetyRisk: raw['Production Risk'] || raw.productionRisk || raw['Safety Risk'] || raw.safetyRisk || '',
        // Metadata for editing
        _rowIndex: raw._rowIndex,
        _sheetName: raw._sheetName,
        _zone: raw._zone
    };
}
/**
 * Derive zone name from a sheet name (e.g., "East Zone Dashboard" -> "East")
 * @param {string} sheetName
 * @return {string|null}
 */
function deriveZoneFromSheetName_(sheetName) {
    if (!sheetName)
        return null;
    const match = String(sheetName).match(/^(East|Central|South|West)\s+/i);
    return match ? match[1] : null;
}
// ============================================
// SUBMISSION HANDLER
// ============================================
/**
 * Process Full Entry submission
 * @param {Object} formData - Raw form payload from client
 * @return {Object} result payload consumed by UI
 */
function processFullEntry(formData) {
    Logger.log('=== processFullEntry START ===');
    Logger.log('Form data keys: ' + Object.keys(formData || {}).join(', '));
    try {
        Logger.log('Running validation...');
        const validation = validateFullEntry(formData);
        if (!validation.valid) {
            Logger.log('Validation failed: ' + validation.errors.join('; '));
            return {
                success: false,
                error: 'Please correct the following: ' + validation.errors.join('; ')
            };
        }
        Logger.log('Validation passed');
        Logger.log('Sanitizing form data...');
        const sanitized = sanitizeFullEntry(formData);
        Logger.log('Sanitization complete');
        // Completion behavior: if user marks item complete (or 100%), auto-set completion fields
        const statusNorm = String(sanitized.status || '').trim();
        if (statusNorm === 'Complete' || statusNorm === 'Closed' || sanitized.percentComplete === 100) {
            sanitized.percentComplete = 100;
            if (!sanitized.completionDate)
                sanitized.completionDate = new Date();
            if (statusNorm !== 'Complete' && statusNorm !== 'Closed') {
                sanitized.status = 'Complete';
            }
        }
        // Check for explicit edit mode flag OR existing actionId
        // Handle both boolean true and string 'true' from form submission
        const isEditMode = formData.isEdit === true ||
            formData.isEdit === 'true' ||
            (formData.editActionId && String(formData.editActionId).trim() !== '') ||
            (formData.actionId && String(formData.actionId).trim() !== '');
        const actionId = isEditMode
            ? String(formData.editActionId || formData.actionId).trim()
            : generateActionId(sanitized.plant, sanitized.sourceCode || sanitized.sourceType || DEFAULT_SOURCE || 'BW', new Date());
        Logger.log(`processFullEntry: isEditMode=${isEditMode}, actionId=${actionId}, formData.isEdit=${formData.isEdit}, formData.editActionId=${formData.editActionId}`);
        // Determine zone from plant
        const zone = getZoneFromPlant(sanitized.plant);
        const entryData = buildFullEntryRecord({
            ...sanitized,
            actionId: actionId,
            zone: zone,
            enteredBy: isEditMode ? (formData.enteredBy || Session.getActiveUser().getEmail()) : Session.getActiveUser().getEmail() || 'unknown@asu.com',
            dateEntered: isEditMode ? formData.dateEntered : new Date(),
            dateModified: new Date()
        });
        let result;
        if (isEditMode) {
            // Update existing entry in Zone Tracker sheet
            result = typeof updateZoneEntry === 'function'
                ? updateZoneEntry(actionId, entryData, zone)
                : { success: false, error: 'Update function not available' };
            if (result.success) {
                result.actionId = actionId;
            }
        }
        else {
            // Create new entry in zone sheet (per Phase 1D spec - zone sheets are source of truth)
            // This will automatically sync to Main Tracker
            result = createZoneEntry(entryData, zone);
        }
        if (!result.success) {
            return {
                success: false,
                error: result.error || 'Unable to save entry'
            };
        }

        // ROCC Integration: Handle both new escalations and updates to existing items
        if (sanitized.roccSupport === 'Yes') {
            try {
                if (isEditMode) {
                    // Update existing ROCC item instantly (instead of waiting for hourly sync)
                    if (typeof updateROCCItemFromPlantTracker === 'function') {
                        const roccUpdates = {
                            systemTag: sanitized.systemTag,
                            description: sanitized.issueDescription,
                            immediateAction: sanitized.immediateAction,
                            correctiveAction: sanitized.correctiveAction || sanitized.recommendedAction,
                            status: sanitized.status,
                            priority: sanitized.priority,
                            responsible: sanitized.responsible,
                            targetDate: sanitized.targetDate,
                            percentComplete: sanitized.percentComplete,
                            completionDate: sanitized.completionDate,
                            woNumber: sanitized.woNumber,
                            woStatus: sanitized.woStatus,
                            mocSapNumber: sanitized.mocSapNumber,
                            mocStatus: sanitized.mocStatus,
                            rootCause: sanitized.rootCause,
                            notes: sanitized.notes || sanitized.remarks
                        };
                        const roccResult = updateROCCItemFromPlantTracker(actionId, roccUpdates);
                        if (roccResult.success) {
                            Logger.log(`ROCC instant sync successful for edit: ${actionId}`);
                        } else {
                            Logger.log(`ROCC instant sync note: ${roccResult.error || roccResult.message}`);
                        }
                    }
                } else {
                    // New entry - escalate to ROCC Dashboard
                    const roccPayload = Object.assign({}, entryData, {
                        actionId: result.actionId || actionId,
                        zone: result.zone || zone
                    });
                    const roccResult = escalateToROCCFromFormSubmission(roccPayload, result.zone || zone, result.row);
                    if (roccResult.success) {
                        Logger.log(`Full Entry ROCC escalation successful: ${result.actionId || actionId}`);
                    } else {
                        Logger.log(`Full Entry ROCC escalation skipped/failed: ${roccResult.error}`);
                    }
                }
            } catch (roccError) {
                Logger.log(`Full Entry ROCC error: ${roccError.toString()}`);
                // Don't fail the submission - ROCC sync is non-blocking
            }
        }

        const showRca = (String(entryData.status || '').trim() === 'Complete') && typeof showSimpleRcaPopup === 'function';
        return {
            success: true,
            actionId: result.actionId || actionId,
            row: result.row,
            zone: result.zone || zone,
            sheetName: result.sheetName || ((result.zone || zone) ? `${result.zone || zone} Zone Tracker` : ''),
            mode: isEditMode ? 'updated' : 'created',
            showRca: showRca
        };
    }
    catch (error) {
        logError('processFullEntry', error);
        return {
            success: false,
            error: error.message || 'Unexpected error while saving'
        };
    }
}
// ============================================
// VALIDATION & SANITIZATION
// ============================================
/**
 * Validate required Full Entry fields
 * @param {Object} formData
 * @return {{valid: boolean, errors: string[]}}
 */
function validateFullEntry(formData) {
    const errors = [];
    // Note: Zone Tracker uses DATE_ENTERED (auto-populated), not meetingDate
    // meetingDate is optional for backdating; dateEntered is set automatically
    const requiredFields = [
        { key: 'plant', label: 'Plant' },
        { key: 'systemTag', label: 'System Tag / Asset ID' },
        { key: 'category', label: 'Category' },
        { key: 'priority', label: 'Priority' },
        { key: 'issueDescription', label: 'Issue Description' },
        { key: 'immediateAction', label: 'Immediate Action' },
        { key: 'responsible', label: 'Responsible Party' },
        { key: 'targetDate', label: 'Target Completion Date' },
        { key: 'productionImpact', label: 'Production Impact' },
        { key: 'status', label: 'Status' }
    ];
    requiredFields.forEach(field => {
        const value = formData && formData[field.key];
        if (!value || value.toString().trim() === '') {
            errors.push(field.label + ' is required');
        }
    });
    if (formData && formData.issueDescription && formData.issueDescription.trim().length < 10) {
        errors.push('Issue Description must be at least 10 characters');
    }
    if (formData && formData.immediateAction && formData.immediateAction.trim().length < 5) {
        errors.push('Immediate Action must be at least 5 characters');
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Sanitize and normalize incoming payload
 * @param {Object} formData
 * @return {Object}
 */
function sanitizeFullEntry(formData) {
    const clean = value => (value && typeof value === 'string') ? value.trim() : (value || '');
    const cleanText = (value, max) => {
        const text = clean(value);
        return max ? text.substring(0, max) : text;
    };
    const parseDateValue = value => {
        if (!value)
            return '';
        const parsed = new Date(value);
        return isNaN(parsed.getTime()) ? '' : parsed;
    };
    const parseNumberValue = value => {
        if (value === null || value === undefined || value === '')
            return 0;
        const num = parseFloat(String(value).replace(/[^0-9.-]/g, ''));
        return isNaN(num) ? 0 : num;
    };
    const parsePercent = value => {
        if (!value && value !== 0)
            return 0;
        const num = parseInt(value, 10);
        return isNaN(num) ? 0 : Math.max(0, Math.min(100, num));
    };
    const plant = clean(formData.plant);
    const zone = clean(formData.zone) || getZoneFromPlant(plant) || '';
    return {
        // ID source/type code (for Action ID generation)
        sourceCode: clean(formData.sourceCode || formData.sourceType || DEFAULT_SOURCE || 'BW'),
        // Location (D-F)
        plant: plant,
        zone: zone,
        systemTag: clean(formData.systemTag),
        equipmentType: clean(formData.equipmentType),
        // Classification (G-I)
        category: clean(formData.category),
        subcategory: clean(formData.subcategory),
        productionImpact: clean(formData.productionImpact),
        productionRisk: clean(formData.productionRisk),
        // Description (J-L)
        issueDescription: cleanText(formData.issueDescription, 2000),
        immediateAction: cleanText(formData.immediateAction, 1000),
        recommendedAction: cleanText(formData.recommendedAction, 1500), // Maps to Corrective Action
        // Assignment (M-P)
        responsible: clean(formData.responsible),
        priority: clean(formData.priority),
        targetDate: parseDateValue(formData.targetDate),
        status: clean(formData.status) || 'Open',
        // Progress (Q-R)
        percentComplete: parsePercent(formData.percentComplete),
        completionDate: parseDateValue(formData.completionDate),
        // Work Order (S-U)
        workOrderNumber: clean(formData.workOrderNumber || formData.woNumber),
        woStatus: clean(formData.woStatus),
        woFollowupDate: parseDateValue(formData.woFollowupDate),
        // MOC (V-X)
        mocRequired: clean(formData.mocRequired),
        mocNumber: clean(formData.mocNumber || formData.mocSapNumber),
        mocStatus: clean(formData.mocStatus),
        mocFollowupDate: parseDateValue(formData.mocFollowupDate),
        // RCA (Y-AA)
        rootCause: cleanText(formData.rootCause, 1500),
        actualCost: parseNumberValue(formData.actualCost),
        lessonsLearned: cleanText(formData.lessonsLearned, 2000),
        // ROCC Operations (AD-AE)
        roccSupport: clean(formData.roccSupport),
        supportNeeded: clean(formData.supportNeeded === 'None' ? '' : formData.supportNeeded),
        roccNotes: cleanText(formData.roccNotes, 2000),
        // Production Loss (AG-AH)
        productionLossHours: parseNumberValue(formData.productionLossHours),
        productionLossValue: parseNumberValue(formData.productionLossValue),
        // Efficiency (Potential Dollars)
        potentialDollars: parseNumberValue(formData.potentialDollars),
        // Notes
        // Keep "Remarks" separate from "ROCC Notes" so they can be stored in dedicated columns.
        remarks: cleanText(formData.remarks, 5000)
    };
}
/**
 * Build notes field combining remarks and ROCC notes
 */
function buildNotesField(remarks, roccNotes, roccSupport) {
    const parts = [];
    if (remarks && remarks.trim()) {
        parts.push(remarks.trim());
    }
    if (roccSupport === 'Yes' && roccNotes && roccNotes.trim()) {
        parts.push(`[ROCC Notes: ${roccNotes.trim()}]`);
    }
    return parts.join(' | ').substring(0, 5000);
}
// ============================================
// DATA MAPPING
// ============================================
/**
 * Map sanitized payload to Zone Tracker schema fields (52 columns)
 * Zone Tracker is source of truth; syncs to slim Action Tracker
 * @param {Object} data - sanitized form data + metadata
 * @return {Object}
 */
function buildFullEntryRecord(data) {
    const targetDate = data.targetDate || addDays(new Date(), FULL_ENTRY_FORM_CONFIG.defaultTargetDays);

    // Build remarks - only MOC Required goes here now
    let remarks = data.remarks || '';
    if (data.mocRequired) {
        const mocPart = 'MOC Required: ' + data.mocRequired;
        remarks = mocPart + (remarks ? ' | ' + remarks : '');
    }

    return {
        // Identification / audit (1-3)
        actionId: data.actionId,
        dateEntered: data.dateEntered || new Date(),
        enteredBy: data.enteredBy,
        // Location (4-7)
        plant: data.plant,
        zone: data.zone,
        systemTag: data.systemTag,
        equipmentType: data.equipmentType || '',
        // Classification (8-10)
        category: data.category,
        subCategory: data.subcategory,
        productionImpact: data.productionImpact,
        // Description / actions (11-13)
        issueDescription: data.issueDescription,
        immediateAction: data.immediateAction,
        correctiveAction: data.recommendedAction,
        // Ownership / tracking (14-19)
        responsible: data.responsible,
        priority: data.priority,
        targetDate: targetDate,
        status: data.status,
        percentComplete: data.percentComplete,
        completionDate: data.completionDate || (data.percentComplete === 100 ? new Date() : ''),
        // Work Order (20-22)
        woNumber: data.workOrderNumber,
        woStatus: data.woStatus || '',
        woFollowupDate: data.woFollowupDate || '',
        // MOC (23-25)
        mocSapNumber: data.mocNumber,
        mocStatus: data.mocStatus || '',
        mocFollowupDate: data.mocFollowupDate || '',
        // RCA / closeout (26-28)
        rootCause: data.rootCause || '',
        actualCost: data.actualCost || 0,
        lessonsLearned: data.lessonsLearned || '',
        // Calculated / flags (29-30) - auto-computed
        daysOpen: 0,
        overdueFlag: '',
        // Notes / timestamps (31-32)
        notes: data.notes || '',
        dateModified: data.dateModified || new Date(),
        // Extended fields (33-52)
        mocLink: data.mocLink || '',
        rcaRequired: data.rcaRequired || '',
        rcaType: data.rcaType || '',
        contributingFactors: data.contributingFactors || '',
        roccSupport: data.roccSupport || '',
        supportNeeded: data.supportNeeded || '',
        roccNotes: data.roccNotes || '',
        roccStatus: data.roccStatus || '',
        estimatedCost: data.estimatedCost || 0,
        costBenefit: data.costBenefit || '',
        downtimeHours: data.productionLossHours || data.downtimeHours || 0,
        productionLoss: data.productionLossValue || data.productionLoss || 0,
        timelineHistory: data.timelineHistory || '',
        relatedIssues: data.relatedIssues || '',
        escalationLevel: data.escalationLevel || '',
        productionRisk: data.productionRisk || data.safetyRisk || '',
        meetingDate: data.meetingDate || '',
        preventiveAction: data.preventiveAction || '',
        closedDate: data.closedDate || '',
        remarks: remarks
    };
}
/**
 * Build updates object from entryData for updateEntry function
 * Maps entryData keys to Zone Tracker column header names (52 columns)
 * @param {Object} entryData - Entry data object from buildFullEntryRecord
 * @return {Object} Updates object with column headers as keys
 */
function buildUpdatesFromEntryData(entryData) {
    // Map internal field names to Zone Tracker column headers (52-column schema)
    const fieldToHeader = {
        // Identification / audit (1-3)
        actionId: 'Action ID',
        dateEntered: 'Date Entered',
        enteredBy: 'Entered By',
        // Location (4-7)
        plant: 'Plant',
        zone: 'Zone',
        systemTag: 'System Tag',
        equipmentType: 'Equipment Type',
        // Classification (8-10)
        category: 'Category',
        subCategory: 'Sub-Category',
        productionImpact: 'Production Impact',
        // Description / actions (11-13)
        issueDescription: 'Issue Description',
        immediateAction: 'Immediate Action',
        correctiveAction: 'Corrective Action',
        // Ownership / tracking (14-19)
        responsible: 'Responsible',
        priority: 'Priority',
        targetDate: 'Target Date',
        status: 'Status',
        percentComplete: '% Complete',
        completionDate: 'Completion Date',
        // Work Order (20-22)
        woNumber: 'WO Number',
        woStatus: 'WO Status',
        woFollowupDate: 'WO Follow-up Date',
        // MOC (23-25)
        mocSapNumber: 'MOC SAP#',
        mocStatus: 'MOC Status',
        mocFollowupDate: 'MOC Follow-up Date',
        // RCA / closeout (26-28)
        rootCause: 'Root Cause',
        actualCost: 'Actual Cost',
        lessonsLearned: 'Lessons Learned',
        // Calculated / flags (29-30)
        daysOpen: 'Days Open',
        overdueFlag: 'Overdue Flag',
        // Notes / timestamps (31-32)
        notes: 'Notes',
        dateModified: 'Date Modified',
        // Extended fields (33-52)
        mocLink: 'MOC Link',
        rcaRequired: 'RCA Required',
        rcaType: 'RCA Type',
        contributingFactors: 'Contributing Factors',
        roccSupport: 'ROCC Support',
        supportNeeded: 'Support Needed',
        roccNotes: 'Operator Notes',
        roccStatus: 'ROCC Status',
        estimatedCost: 'Estimated Cost',
        costBenefit: 'Cost Benefit',
        downtimeHours: 'Downtime Hours',
        productionLoss: 'Production Loss',
        timelineHistory: 'Timeline/History',
        relatedIssues: 'Related Issues',
        escalationLevel: 'Escalation Level',
        productionRisk: 'Production Risk',
        meetingDate: 'Meeting Date',
        preventiveAction: 'Preventive Action',
        closedDate: 'Closed Date',
        remarks: 'Remarks'
    };
    const updates = {};
    for (const [key, value] of Object.entries(entryData)) {
        const headerName = fieldToHeader[key];
        if (headerName && value !== undefined) {
            updates[headerName] = value;
        }
    }
    // Always update modification timestamp
    updates['Date Modified'] = new Date();
    return updates;
}
/**
 * Combine optional narrative details into Notes column
 * Note: rootCause, actualCost, lessonsLearned are stored in dedicated columns
 * @param {Object} data
 * @return {string}
 */

