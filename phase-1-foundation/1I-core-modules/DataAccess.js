/**
 * ============================================================================
 * DATAACCESS.GS - DATA ACCESS LAYER
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * All database operations for actions and meetings:
 * - CRUD operations (Create, Read, Update, Delete)
 * - Query functions
 * - Statistics and aggregations
 * - Multi-plant filtering
 *
 * @version 2.0.0
 * @requires Config.gs, Schema.gs, IDGenerators.gs
 * ============================================================================
 */
// ============================================================================
// HELPER FUNCTIONS
// ============================================================================
/**
 * Convert a 1-based column number to a letter (1=A, 2=B, 27=AA, etc.)
 * @param {number} column - 1-based column number
 * @return {string} Column letter(s)
 */
function columnToLetter_(column) {
    let letter = '';
    let temp = column;
    while (temp > 0) {
        temp--;
        letter = String.fromCharCode(65 + (temp % 26)) + letter;
        temp = Math.floor(temp / 26);
    }
    return letter;
}
// ============================================================================
// SPREADSHEET ACCESS
// ============================================================================
/**
 * Get the active spreadsheet
 * @return {Spreadsheet} Active spreadsheet
 */
function getSpreadsheet() {
    return SpreadsheetApp.getActiveSpreadsheet();
}
/**
 * Get a sheet by name
 * @param {string} sheetName - Name of the sheet
 * @return {Sheet|null} Sheet or null if not found
 */
function getSheet(sheetName) {
    const ss = getSpreadsheet();
    return ss.getSheetByName(sheetName);
}
/**
 * Get the Action Tracker sheet
 * @return {Sheet} Action Tracker sheet
 */
function getActionTrackerSheet() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.ACTION_TRACKER);
    if (!sheet) {
        throw new Error('Action Tracker sheet not found');
    }
    return sheet;
}
/**
 * Get the Meeting Log sheet
 * @return {Sheet} Meeting Log sheet
 */
function getMeetingLogSheet() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.MEETING_LOG);
    if (!sheet) {
        throw new Error('Meeting Log sheet not found');
    }
    return sheet;
}
/**
 * Get the Main Tracker sheet (alias for Action Tracker)
 * @return {Sheet|null} Main Tracker sheet or null if not found
 */
function getMainTrackerSheet() {
    return getSheet(CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER);
}
/**
 * Get a Zone Tracker sheet by zone name
 * @param {string} zoneName - Zone name (East, Central, South, West)
 * @return {Sheet|null} Zone sheet or null if not found
 */
function getZoneSheet(zoneName) {
    const sheetName = CONFIG.ZONE_SHEETS[zoneName] || ZONE_SHEETS[zoneName];
    if (!sheetName) {
        return null;
    }
    return getSheet(sheetName);
}
/**
 * Get the Reference Data sheet
 * @return {Sheet|null} Reference Data sheet or null if not found
 */
function getReferenceDataSheet() {
    return getSheet(CONFIG.SHEET_NAMES.REFERENCE_DATA || 'Reference Data');
}
/**
 * Find row number by Action ID in a zone sheet
 * @param {string} actionId - Action ID to find
 * @param {string} zoneName - Zone name
 * @return {number} Row number (1-based) or 0 if not found
 */
function findRowByActionId(actionId, zoneName) {
    const sheet = getZoneSheet(zoneName);
    if (!sheet)
        return 0;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return 0;
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
        if (ids[i][0] === actionId) {
            return i + 2; // +2 for header row and 0-index
        }
    }
    return 0;
}
/**
 * Find row number by Action ID in Archive sheet
 * @param {string} actionId - Action ID to find
 * @return {number} Row number (1-based) or 0 if not found
 */
function findRowInArchive(actionId) {
    const sheet = getSheet(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
    if (!sheet)
        return 0;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return 0;
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
        if (ids[i][0] === actionId) {
            return i + 2;
        }
    }
    return 0;
}
/**
 * Extract zone from Action ID (e.g., "E-BOZR-25-0001" -> "East")
 * @param {string} actionId - Action ID
 * @return {string|null} Zone name or null if not found
 */
function getZoneFromActionId(actionId) {
    if (!actionId || typeof actionId !== 'string')
        return null;
    // Prefer parser when available (supports current + legacy formats).
    try {
        if (typeof parseActionId === 'function') {
            const parsed = parseActionId(actionId);
            if (parsed && parsed.format === 'PLANT_TYPE_YYDDD_SEQ' && parsed.plantCode) {
                const plant = (typeof getPlantConfig === 'function') ? getPlantConfig(parsed.plantCode) : null;
                return plant ? plant.zone : null;
            }
            if (parsed && parsed.format === 'ZONE_PLANT_YY_SEQ' && parsed.zoneCode) {
                const zoneMapping = { E: 'East', C: 'Central', S: 'South', W: 'West' };
                return zoneMapping[String(parsed.zoneCode).toUpperCase()] || null;
            }
        }
    }
    catch (e) { }
    // Fallback: legacy zone-coded format Z-PLANT-YY-SEQ (e.g., E-BOZR-25-0001)
    const parts = actionId.split('-');
    if (parts.length < 2)
        return null;
    const zoneCode = parts[0].toUpperCase();
    const zoneMapping = {
        'E': 'East',
        'C': 'Central',
        'S': 'South',
        'W': 'West'
    };
    return zoneMapping[zoneCode] || null;
}
// ============================================================================
// ACTION CRUD OPERATIONS
// ============================================================================
// ============================================================================
// ZONE TRACKER CRUD OPERATIONS (source of truth)
// ============================================================================
/**
 * Create a new entry in the Zone Tracker sheet.
 * Accepts either a Full Entry record (from buildFullEntryRecord) OR Quick Entry sanitized payload.
 * @param {Object} data
 * @param {string} zoneName - East/Central/South/West
 * @return {{success:boolean, actionId?:string, row?:number, zone?:string, error?:string}}
 */
function createZoneEntry(data, zoneName) {
    try {
        const zone = String(zoneName || '').trim() || (data && data.plant ? getZoneFromPlant(data.plant) : '');
        const sheet = getZoneSheet(zone);
        if (!sheet)
            return { success: false, error: 'Zone Tracker sheet not found for zone: ' + zone };
        const now = new Date();
        const user = Session.getActiveUser().getEmail() || 'unknown@asu.com';
        // Normalize into the Full Entry "entryData" shape expected by buildUpdatesFromEntryData
        let entryData = data;
        if (!entryData || !entryData.actionId || entryData.dateEntered === undefined) {
            const plant = (data && data.plant) ? String(data.plant).trim() : '';
            const source = (data && (data.sourceCode || data.sourceType)) ? String(data.sourceCode || data.sourceType).trim() : (typeof DEFAULT_SOURCE !== 'undefined' ? DEFAULT_SOURCE : 'BW');
            const meetingDate = (typeof parseDateInputLocal === 'function')
                ? parseDateInputLocal((data && data.meetingDate) ? data.meetingDate : null, true)
                : ((data && data.meetingDate) ? new Date(data.meetingDate) : null);
            const safeMeetingDate = (meetingDate && !isNaN(meetingDate.getTime())) ? meetingDate : null;
            const actionId = (data && data.actionId) ? String(data.actionId).trim() : generateActionId(plant, source, safeMeetingDate || new Date());
            // Build a minimal "sanitized full entry" payload for buildFullEntryRecord (52-column schema)
            const targetDateRaw = (data && data.targetDate) ? data.targetDate : '';
            const targetDate = (typeof parseDateInputLocal === 'function')
                ? parseDateInputLocal(targetDateRaw)
                : (targetDateRaw ? new Date(targetDateRaw) : '');
            const sanitizedLike = {
                // Identification / audit (1-3)
                actionId: actionId,
                dateEntered: now,
                enteredBy: user,
                // Location (4-7)
                plant: plant,
                zone: zone,
                systemTag: data.systemTag || '',
                equipmentType: data.equipmentType || '',
                // Classification (8-10)
                category: data.category || '',
                subcategory: data.subCategory || data.subcategory || '',
                productionImpact: data.productionImpact || '',
                // Description / actions (11-13)
                issueDescription: data.issueDescription || '',
                immediateAction: data.immediateAction || '',
                recommendedAction: data.recommendedAction || data.correctiveAction || '',
                // Ownership / tracking (14-19)
                responsible: data.responsible || '',
                priority: data.priority || '',
                targetDate: (targetDate && targetDate.getTime && !isNaN(targetDate.getTime()))
                    ? targetDate
                    : (data.targetDate || ''),
                status: data.status || 'Open',
                percentComplete: data.percentComplete || 0,
                completionDate: data.completionDate || '',
                // Work Order (20-22)
                workOrderNumber: data.woNumber || data.workOrderNumber || '',
                woStatus: data.woStatus || '',
                woFollowupDate: data.woFollowupDate || '',
                // MOC (23-25)
                mocNumber: data.mocSapNumber || data.mocNumber || '',
                mocStatus: data.mocStatus || '',
                mocFollowupDate: data.mocFollowupDate || '',
                // RCA / closeout (26-28)
                rootCause: data.rootCause || '',
                actualCost: data.actualCost || 0,
                lessonsLearned: data.lessonsLearned || '',
                // Notes / timestamps (31-32)
                notes: data.notes || '',
                dateModified: now,
                // Extended fields (33-52)
                mocLink: data.mocLink || '',
                rcaRequired: data.rcaRequired || '',
                rcaType: data.rcaType || '',
                contributingFactors: data.contributingFactors || '',
                roccSupport: data.roccSupport || '',
                supportNeeded: data.roccType || data.supportNeeded || '',
                roccNotes: data.roccNotes || '',
                roccStatus: data.roccStatus || '',
                estimatedCost: data.estimatedCost || 0,
                costBenefit: data.costBenefit || '',
                productionLossHours: data.prodLossHours || data.productionLossHours || data.downtimeHours || 0,
                productionLossValue: data.prodLossValue || data.productionLossValue || data.productionLoss || 0,
                timelineHistory: data.timelineHistory || '',
                relatedIssues: data.relatedIssues || '',
                escalationLevel: data.escalationLevel || '',
                productionRisk: data.productionRisk || data.safetyRisk || '',
                meetingDate: safeMeetingDate || '',
                preventiveAction: data.preventiveAction || '',
                closedDate: data.closedDate || '',
                // MOC Required stored in Remarks
                mocRequired: data.mocRequired || '',
                remarks: data.remarks || ''
            };
            entryData = (typeof buildFullEntryRecord === 'function') ? buildFullEntryRecord(sanitizedLike) : sanitizedLike;
            entryData.actionId = actionId;
            entryData.dateEntered = entryData.dateEntered || now;
            entryData.enteredBy = entryData.enteredBy || user;
            entryData.dateModified = now;
        }
        const lastCol = sheet.getLastColumn();
        const headersAll = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
        const headerColCount = getLastNonEmptyHeaderColForZoneEntry_(headersAll);
        const headers = headersAll.slice(0, headerColCount);
        const headerIndex = {};
        headers.forEach((h, idx) => { headerIndex[String(h || '').trim()] = idx; });
        const updates = (typeof buildUpdatesFromEntryData === 'function')
            ? buildUpdatesFromEntryData(entryData)
            : {};
        const rowValues = new Array(headerColCount).fill('');
        Object.keys(updates).forEach(headerName => {
            const idx = headerIndex[String(headerName).trim()];
            if (idx === undefined)
                return;
            rowValues[idx] = updates[headerName];
        });
        // Ensure mandatory fields exist
        if (headerIndex['Action ID'] !== undefined)
            rowValues[headerIndex['Action ID']] = entryData.actionId || rowValues[headerIndex['Action ID']];
        if (headerIndex['Date Entered'] !== undefined && !rowValues[headerIndex['Date Entered']])
            rowValues[headerIndex['Date Entered']] = now;
        if (headerIndex['Entered By'] !== undefined && !rowValues[headerIndex['Entered By']])
            rowValues[headerIndex['Entered By']] = user;
        // Days Open will be set via formula after row is appended (see below)
        // Compute and set Overdue Flag based on Target Date
        if (headerIndex['Overdue Flag'] !== undefined) {
            rowValues[headerIndex['Overdue Flag']] = computeOverdueFlagFromZoneRow_(headerIndex, rowValues);
        }
        sheet.appendRow(rowValues);
        const createdRow = sheet.getLastRow();
        // Set Days Open formula so it auto-updates daily
        if (headerIndex['Days Open'] !== undefined && headerIndex['Date Entered'] !== undefined) {
            const daysOpenCol = headerIndex['Days Open'] + 1; // Convert to 1-based
            const dateEnteredCol = headerIndex['Date Entered'] + 1; // Convert to 1-based
            const dateEnteredColLetter = columnToLetter_(dateEnteredCol);
            // Formula: =IF(B2="","",MAX(0,DAYS(TODAY(),B2))) where B is the Date Entered column
            const formula = '=IF(' + dateEnteredColLetter + createdRow + '="","",MAX(0,DAYS(TODAY(),' + dateEnteredColLetter + createdRow + ')))';
            sheet.getRange(createdRow, daysOpenCol).setFormula(formula);
        }
        // Keep the slim "Action Tracker" (main tracker) in sync so dashboards populate.
        // Zone trackers are the source of truth; Action Tracker is the global, cross-zone view.
        let actionTrackerSynced = false;
        let actionTrackerRow = 0;
        let actionTrackerError = '';
        try {
            const sync = upsertActionTrackerFromZoneRow_(headers, rowValues, zone);
            actionTrackerSynced = !!(sync && sync.synced);
            actionTrackerRow = sync && sync.row ? Number(sync.row) : 0;
            actionTrackerError = sync && sync.error ? String(sync.error) : '';
        }
        catch (e) {
            actionTrackerSynced = false;
            actionTrackerRow = 0;
            actionTrackerError = String(e && e.message ? e.message : e);
        }
        // Flush all pending changes to the spreadsheet before refreshing dashboard
        // This ensures the new row data is committed and formulas can see it
        try {
            SpreadsheetApp.flush();
        }
        catch (e) {
            // Non-fatal
        }
        // Refresh the zone dashboard so new entry appears with checkbox
        if (typeof refreshZoneDashboardForZone === 'function') {
            try {
                refreshZoneDashboardForZone(zone);
            }
            catch (e) {
                // Non-fatal: dashboard refresh failure shouldn't fail the entry creation
                console.log('Dashboard refresh after entry creation failed:', e && e.message ? e.message : e);
            }
        }
        return {
            success: true,
            actionId: entryData.actionId,
            row: createdRow,
            zone: zone,
            sheetName: sheet.getName(),
            actionTrackerSynced,
            actionTrackerRow,
            actionTrackerError: actionTrackerError || ''
        };
    }
    catch (error) {
        return { success: false, error: error.message || String(error) };
    }
}
/**
 * Upsert (insert/update) an Action Tracker row based on a Zone Tracker row.
 * This is required because Zone Dashboards are formula-driven off the Action Tracker.
 *
 * @param {Array<string>} zoneHeaders - Header row values from the zone sheet (trimmed to headerColCount)
 * @param {Array<any>} zoneRowValues - Row values aligned to zoneHeaders
 * @param {string} zoneFallback - Zone name when the Zone column is missing/blank
 * @return {{synced:boolean, row?:number, error?:string}}
 */
function upsertActionTrackerFromZoneRow_(zoneHeaders, zoneRowValues, zoneFallback) {
    try {
        const mainSheet = getMainTrackerSheet();
        if (!mainSheet)
            return { synced: false, error: 'Action Tracker sheet not found' };
        const actionHeaders = (typeof HEADERS !== 'undefined' && HEADERS && HEADERS.ACTION_TRACKER) ? HEADERS.ACTION_TRACKER : null;
        if (!actionHeaders || !actionHeaders.length)
            return { synced: false, error: 'HEADERS.ACTION_TRACKER not defined' };
        const headerIndex = {};
        (zoneHeaders || []).forEach((h, idx) => { headerIndex[String(h || '').trim()] = idx; });
        const actionIdIdx = headerIndex['Action ID'];
        const actionId = String((actionIdIdx !== undefined ? zoneRowValues[actionIdIdx] : (zoneRowValues && zoneRowValues[0])) || '').trim();
        if (!actionId)
            return { synced: false, error: 'Missing Action ID' };
        // Build the slim action row (16 columns) from the zone row using header-name mapping.
        const outRow = new Array(actionHeaders.length).fill('');
        for (let i = 0; i < actionHeaders.length; i++) {
            const h = String(actionHeaders[i] || '').trim();
            const idx = headerIndex[h];
            if (idx !== undefined)
                outRow[i] = zoneRowValues[idx];
        }
        // Ensure Zone is present (sometimes Zone column is blank in older sheets).
        const zoneCol = actionHeaders.indexOf('Zone');
        if (zoneCol >= 0) {
            const cur = outRow[zoneCol];
            if (cur === null || cur === undefined || String(cur).trim() === '') {
                outRow[zoneCol] = zoneFallback || '';
            }
        }
        // Leave Days Open blank - we'll set formula after writing row
        const daysCol = actionHeaders.indexOf('Days Open');
        if (daysCol >= 0) {
            outRow[daysCol] = ''; // Will be replaced with formula
        }
        // Ensure Overdue Flag is populated
        const overdueCol = actionHeaders.indexOf('Overdue Flag');
        if (overdueCol >= 0) {
            // Always recompute Overdue Flag to keep it current
            outRow[overdueCol] = computeOverdueFlagFromZoneRow_(headerIndex, zoneRowValues);
        }
        // Find existing row in Action Tracker (column A is Action ID).
        let rowIndex = 0;
        const lastRow = mainSheet.getLastRow();
        if (lastRow >= 2) {
            try {
                const match = mainSheet
                    .getRange(2, 1, lastRow - 1, 1)
                    .createTextFinder(actionId)
                    .matchEntireCell(true)
                    .findNext();
                if (match)
                    rowIndex = match.getRow();
            }
            catch (e) {
                rowIndex = 0;
            }
        }
        let finalRow = rowIndex;
        if (rowIndex) {
            mainSheet.getRange(rowIndex, 1, 1, outRow.length).setValues([outRow]);
        } else {
            mainSheet.appendRow(outRow);
            finalRow = mainSheet.getLastRow();
        }
        // Set Days Open formula in Action Tracker so it auto-updates daily
        // Action Tracker doesn't have Date Entered column, so we need to find a date column
        // We'll use the zone's Date Entered value to compute, but store as formula referencing Target Date as fallback
        // Actually, let's use a formula that computes from creation - we need to find Date Entered in Action Tracker headers
        // If Action Tracker doesn't have Date Entered, we store static value from zone row
        const actionDateEnteredCol = actionHeaders.indexOf('Date Entered');
        if (daysCol >= 0 && actionDateEnteredCol >= 0) {
            const dateColLetter = columnToLetter_(actionDateEnteredCol + 1); // 1-based
            const formula = '=IF(' + dateColLetter + finalRow + '="","",MAX(0,DAYS(TODAY(),' + dateColLetter + finalRow + ')))';
            mainSheet.getRange(finalRow, daysCol + 1).setFormula(formula);
        } else if (daysCol >= 0) {
            // Fallback: compute static value if no Date Entered column in Action Tracker
            const staticDays = computeDaysOpenFromZoneRow_(headerIndex, zoneRowValues, actionId);
            mainSheet.getRange(finalRow, daysCol + 1).setValue(staticDays);
        }
        return { synced: true, row: finalRow };
    }
    catch (e) {
        return { synced: false, error: String(e && e.message ? e.message : e) };
    }
}
function computeDaysOpenFromZoneRow_(zoneHeaderIndex, zoneRowValues, actionId) {
    try {
        const idxEntered = zoneHeaderIndex && Object.prototype.hasOwnProperty.call(zoneHeaderIndex, 'Date Entered')
            ? zoneHeaderIndex['Date Entered']
            : undefined;
        const raw = (idxEntered !== undefined) ? zoneRowValues[idxEntered] : null;
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        // Prefer Date Entered if present
        try {
            const d = raw instanceof Date ? raw : (raw ? new Date(raw) : null);
            if (d instanceof Date && !isNaN(d.getTime())) {
                const start = new Date(d);
                start.setHours(0, 0, 0, 0);
                const diffMs = today.getTime() - start.getTime();
                const days = Math.floor(diffMs / (1000 * 60 * 60 * 24));
                return days >= 0 ? days : 0;
            }
        }
        catch (e) { }
        // Fallback: derive from Action ID format if available
        try {
            if (actionId && typeof parseActionId === 'function') {
                const parsed = parseActionId(actionId);
                if (parsed && parsed.format === 'PLANT_TYPE_YYDDD_SEQ') {
                    const fullYearNum = parseInt(parsed.fullYear, 10);
                    const dayOfYear = Number(parsed.dayOfYear);
                    if (fullYearNum && dayOfYear && dayOfYear >= 1) {
                        const start = new Date(fullYearNum, 0);
                        start.setHours(0, 0, 0, 0);
                        start.setDate(dayOfYear);
                        const diffMs = today.getTime() - start.getTime();
                        const days = Math.floor(diffMs / (1000 * 60 * 60 * 24));
                        return days >= 0 ? days : 0;
                    }
                }
            }
        }
        catch (e) { }
    }
    catch (e) { }
    return '';
}
/**
 * Compute Overdue Flag based on Target Date and Status.
 * Returns 'Yes' if Target Date < Today AND status is not Closed/Cancelled.
 * @param {Object} zoneHeaderIndex - Map of header names to indices
 * @param {Array} zoneRowValues - Row values from zone tracker
 * @return {string} 'Yes' or ''
 */
function computeOverdueFlagFromZoneRow_(zoneHeaderIndex, zoneRowValues) {
    try {
        const idxTarget = zoneHeaderIndex && Object.prototype.hasOwnProperty.call(zoneHeaderIndex, 'Target Date')
            ? zoneHeaderIndex['Target Date']
            : undefined;
        const idxStatus = zoneHeaderIndex && Object.prototype.hasOwnProperty.call(zoneHeaderIndex, 'Status')
            ? zoneHeaderIndex['Status']
            : undefined;
        const idxCompletion = zoneHeaderIndex && Object.prototype.hasOwnProperty.call(zoneHeaderIndex, 'Completion Date')
            ? zoneHeaderIndex['Completion Date']
            : undefined;
        const rawTarget = (idxTarget !== undefined) ? zoneRowValues[idxTarget] : null;
        const rawStatus = (idxStatus !== undefined) ? String(zoneRowValues[idxStatus] || '').trim() : '';
        const rawCompletion = (idxCompletion !== undefined) ? zoneRowValues[idxCompletion] : null;
        // Not overdue if Closed, Cancelled, or has Completion Date
        if (rawStatus === 'Closed' || rawStatus === 'Cancelled') {
            return '';
        }
        if (rawCompletion && String(rawCompletion).trim() !== '') {
            return '';
        }
        // Check if Target Date is in the past
        if (!rawTarget || String(rawTarget).trim() === '') {
            return '';
        }
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        try {
            const targetDate = rawTarget instanceof Date ? rawTarget : new Date(rawTarget);
            if (targetDate instanceof Date && !isNaN(targetDate.getTime())) {
                targetDate.setHours(0, 0, 0, 0);
                if (targetDate.getTime() < today.getTime()) {
                    return 'Yes';
                }
            }
        }
        catch (e) { }
    }
    catch (e) { }
    return '';
}
/**
 * Repair Days Open column by applying auto-updating formulas to all existing rows.
 * Call this once to fix sheets that have stale static values.
 * Can be run from menu: "Repair Days Open Formulas"
 */
function repairDaysOpenFormulas() {
    const ui = SpreadsheetApp.getUi();
    const result = ui.alert(
        'Repair Days Open Formulas',
        'This will update the Days Open column on all Zone Trackers and the Action Tracker to use auto-updating formulas.\n\nContinue?',
        ui.ButtonSet.YES_NO
    );
    if (result !== ui.Button.YES) {
        return;
    }
    let totalFixed = 0;
    const zones = ['East', 'Central', 'South', 'West'];
    // Fix Zone Trackers
    zones.forEach(function(zone) {
        try {
            const sheet = getZoneSheet(zone);
            if (!sheet) return;
            const lastRow = sheet.getLastRow();
            if (lastRow < 2) return;
            const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
            const dateEnteredCol = headers.indexOf('Date Entered') + 1; // 1-based
            const daysOpenCol = headers.indexOf('Days Open') + 1; // 1-based
            if (dateEnteredCol <= 0 || daysOpenCol <= 0) return;
            const dateColLetter = columnToLetter_(dateEnteredCol);
            // Apply formula to all data rows (2 to lastRow)
            const formulas = [];
            for (let row = 2; row <= lastRow; row++) {
                formulas.push(['=IF(' + dateColLetter + row + '="","",MAX(0,DAYS(TODAY(),' + dateColLetter + row + ')))']);
            }
            sheet.getRange(2, daysOpenCol, lastRow - 1, 1).setFormulas(formulas);
            totalFixed += (lastRow - 1);
        } catch (e) {
            console.log('Error fixing ' + zone + ' Zone Tracker: ' + e.message);
        }
    });
    // Fix Action Tracker
    try {
        const mainSheet = getMainTrackerSheet();
        if (mainSheet) {
            const lastRow = mainSheet.getLastRow();
            if (lastRow >= 2) {
                const headers = mainSheet.getRange(1, 1, 1, mainSheet.getLastColumn()).getValues()[0];
                const dateEnteredCol = headers.indexOf('Date Entered') + 1;
                const daysOpenCol = headers.indexOf('Days Open') + 1;
                if (dateEnteredCol > 0 && daysOpenCol > 0) {
                    const dateColLetter = columnToLetter_(dateEnteredCol);
                    const formulas = [];
                    for (let row = 2; row <= lastRow; row++) {
                        formulas.push(['=IF(' + dateColLetter + row + '="","",MAX(0,DAYS(TODAY(),' + dateColLetter + row + ')))']);
                    }
                    mainSheet.getRange(2, daysOpenCol, lastRow - 1, 1).setFormulas(formulas);
                    totalFixed += (lastRow - 1);
                }
            }
        }
    } catch (e) {
        console.log('Error fixing Action Tracker: ' + e.message);
    }
    ui.alert('Days Open Repair Complete', 'Applied auto-updating formulas to ' + totalFixed + ' rows.', ui.ButtonSet.OK);
}
/**
 * Update an existing entry in the Zone Tracker sheet.
 * @param {string} actionId
 * @param {Object} entryData - Full Entry record (from buildFullEntryRecord)
 * @param {string} zoneName - East/Central/South/West
 * @return {{success:boolean, actionId?:string, row?:number, zone?:string, error?:string}}
 */
function updateZoneEntry(actionId, entryData, zoneName) {
    try {
        const zone = String(zoneName || '').trim() || (entryData && entryData.plant ? getZoneFromPlant(entryData.plant) : '');
        const sheet = getZoneSheet(zone);
        if (!sheet)
            return { success: false, error: 'Zone Tracker sheet not found for zone: ' + zone };
        const idToFind = String(actionId || (entryData && entryData.actionId) || '').trim();
        if (!idToFind)
            return { success: false, error: 'Missing Action ID for update' };
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return { success: false, error: 'Zone Tracker has no data rows' };
        // Find row by Action ID in column A
        const idRange = sheet.getRange(2, 1, lastRow - 1, 1);
        const finder = idRange.createTextFinder(idToFind).matchEntireCell(true);
        const match = finder.findNext();
        if (!match)
            return { success: false, error: 'Action ID not found in ' + zone + ' Zone Tracker: ' + idToFind };
        const rowIndex = match.getRow();
        const lastCol = sheet.getLastColumn();
        const headersAll = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
        const headerColCount = getLastNonEmptyHeaderColForZoneEntry_(headersAll);
        const headers = headersAll.slice(0, headerColCount);
        const headerIndex = {};
        headers.forEach((h, idx) => { headerIndex[String(h || '').trim()] = idx; });
        const updates = (typeof buildUpdatesFromEntryData === 'function')
            ? buildUpdatesFromEntryData(entryData)
            : {};
        const existing = sheet.getRange(rowIndex, 1, 1, headerColCount).getValues()[0] || new Array(headerColCount).fill('');
        const merged = existing.slice();
        Object.keys(updates).forEach(headerName => {
            const idx = headerIndex[String(headerName).trim()];
            if (idx === undefined)
                return;
            // Preserve "entered" metadata on edits
            if ((headerName === 'Date Entered' || headerName === 'Entered By') && merged[idx])
                return;
            merged[idx] = updates[headerName];
        });
        // Always keep Action ID consistent
        if (headerIndex['Action ID'] !== undefined)
            merged[headerIndex['Action ID']] = idToFind;
        // Always update Date Modified if present
        if (headerIndex['Date Modified'] !== undefined)
            merged[headerIndex['Date Modified']] = new Date();
        // Leave Days Open blank in values array - we'll set formula after
        if (headerIndex['Days Open'] !== undefined) {
            merged[headerIndex['Days Open']] = ''; // Will be replaced with formula
        }
        // Recompute Overdue Flag based on Target Date
        if (headerIndex['Overdue Flag'] !== undefined) {
            merged[headerIndex['Overdue Flag']] = computeOverdueFlagFromZoneRow_(headerIndex, merged);
        }
        sheet.getRange(rowIndex, 1, 1, headerColCount).setValues([merged]);
        // Set Days Open formula so it auto-updates daily
        if (headerIndex['Days Open'] !== undefined && headerIndex['Date Entered'] !== undefined) {
            const daysOpenCol = headerIndex['Days Open'] + 1; // Convert to 1-based
            const dateEnteredCol = headerIndex['Date Entered'] + 1; // Convert to 1-based
            const dateEnteredColLetter = columnToLetter_(dateEnteredCol);
            // Formula: =IF(B2="","",MAX(0,DAYS(TODAY(),B2))) where B is the Date Entered column
            const formula = '=IF(' + dateEnteredColLetter + rowIndex + '="","",MAX(0,DAYS(TODAY(),' + dateEnteredColLetter + rowIndex + ')))';
            sheet.getRange(rowIndex, daysOpenCol).setFormula(formula);
        }
        // Keep Action Tracker in sync with Zone Tracker updates (status/priority/etc).
        let actionTrackerSynced = false;
        let actionTrackerRow = 0;
        let actionTrackerError = '';
        try {
            const sync = upsertActionTrackerFromZoneRow_(headers, merged, zone);
            actionTrackerSynced = !!(sync && sync.synced);
            actionTrackerRow = sync && sync.row ? Number(sync.row) : 0;
            actionTrackerError = sync && sync.error ? String(sync.error) : '';
        }
        catch (e) {
            actionTrackerSynced = false;
            actionTrackerRow = 0;
            actionTrackerError = String(e && e.message ? e.message : e);
        }
        return {
            success: true,
            actionId: idToFind,
            row: rowIndex,
            zone: zone,
            sheetName: sheet.getName(),
            actionTrackerSynced,
            actionTrackerRow,
            actionTrackerError: actionTrackerError || ''
        };
    }
    catch (error) {
        return { success: false, error: error.message || String(error) };
    }
}
function getLastNonEmptyHeaderColForZoneEntry_(headers) {
    if (!headers || !Array.isArray(headers))
        return 1;
    for (let i = headers.length - 1; i >= 0; i--) {
        const h = headers[i];
        if (h !== null && h !== undefined && String(h).trim() !== '')
            return i + 1;
    }
    return 1;
}
/**
 * Create a new action
 * @param {Object} actionData - Action data object
 * @return {Object} Result with actionId and success status
 */
function createAction(actionData) {
    try {
        // Validate data (use DataValidation module if available, otherwise Schema)
        let validation;
        if (typeof validateQuickEntryData !== 'undefined') {
            validation = validateQuickEntryData(actionData);
        }
        else if (typeof validateQuickEntry !== 'undefined') {
            validation = validateQuickEntry(actionData);
        }
        else {
            validation = { valid: true, errors: [] }; // No validation available
        }
        if (!validation.valid) {
            return { success: false, errors: validation.errors };
        }
        // Generate Action ID
        const actionId = generateActionId(actionData.plant);
        actionData.actionId = actionId;
        // Set defaults
        actionData.zone = actionData.zone || getZoneForPlant(actionData.plant);
        actionData.status = actionData.status || 'Open';
        actionData.meetingDate = actionData.meetingDate || new Date();
        // Convert to row format
        const row = actionToRow(actionData);
        // Append to sheet
        const sheet = getActionTrackerSheet();
        sheet.appendRow(row);
        logMessage('INFO', `Created action: ${actionId}`, { plant: actionData.plant });
        return {
            success: true,
            actionId: actionId,
            message: `Action ${actionId} created successfully`
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to create action', { error: error.message });
        return { success: false, error: error.message };
    }
}
/**
 * Read an action by ID
 * @param {string} actionId - Action ID
 * @return {Object|null} Action object or null
 */
function getAction(actionId) {
    const sheet = getActionTrackerSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) { // Skip header
        if (data[i][SCHEMA.ACTION_TRACKER.ACTION_ID] === actionId) {
            return rowToAction(data[i]);
        }
    }
    return null;
}
/**
 * Update an existing action
 * @param {string} actionId - Action ID
 * @param {Object} updates - Fields to update
 * @return {Object} Result with success status
 */
function updateAction(actionId, updates) {
    try {
        const sheet = getActionTrackerSheet();
        const data = sheet.getDataRange().getValues();
        // Find the row
        let rowIndex = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][SCHEMA.ACTION_TRACKER.ACTION_ID] === actionId) {
                rowIndex = i + 1; // 1-indexed for sheet operations
                break;
            }
        }
        if (rowIndex === -1) {
            return { success: false, error: 'Action not found' };
        }
        // Apply updates
        for (let field in updates) {
            const colIndex = getColumnIndexForField(field);
            if (colIndex !== -1) {
                sheet.getRange(rowIndex, colIndex + 1).setValue(updates[field]);
            }
        }
        logMessage('INFO', `Updated action: ${actionId}`, updates);
        return {
            success: true,
            actionId: actionId,
            message: `Action ${actionId} updated successfully`
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to update action', { actionId, error: error.message });
        return { success: false, error: error.message };
    }
}
/**
 * Close an action
 * @param {string} actionId - Action ID
 * @param {string} rootCause - Root cause (optional)
 * @param {string} preventiveAction - Preventive action (optional)
 * @return {Object} Result with success status
 */
function closeAction(actionId, rootCause, preventiveAction) {
    return updateAction(actionId, {
        status: 'Closed',
        completionDate: new Date(),
        rootCause: rootCause || '',
        preventiveAction: preventiveAction || ''
    });
}
/**
 * Delete an action (move to archive)
 * @param {string} actionId - Action ID
 * @return {Object} Result with success status
 */
function deleteAction(actionId) {
    try {
        const sheet = getActionTrackerSheet();
        const archiveSheet = getSheet(CONFIG.SHEET_NAMES.ARCHIVE);
        const data = sheet.getDataRange().getValues();
        // Find the row
        let rowIndex = -1;
        let rowData = null;
        for (let i = 1; i < data.length; i++) {
            if (data[i][SCHEMA.ACTION_TRACKER.ACTION_ID] === actionId) {
                rowIndex = i + 1;
                rowData = data[i];
                break;
            }
        }
        if (rowIndex === -1) {
            return { success: false, error: 'Action not found' };
        }
        // Archive the row
        if (archiveSheet) {
            rowData.push(new Date()); // Add archive timestamp
            rowData.push('Deleted'); // Add archive reason
            archiveSheet.appendRow(rowData);
        }
        // Delete from main sheet
        sheet.deleteRow(rowIndex);
        logMessage('INFO', `Deleted action: ${actionId}`);
        return {
            success: true,
            actionId: actionId,
            message: `Action ${actionId} archived and deleted`
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to delete action', { actionId, error: error.message });
        return { success: false, error: error.message };
    }
}
/**
 * Get column index for a field name
 * @param {string} fieldName - Field name (camelCase)
 * @return {number} Column index or -1
 */
function getColumnIndexForField(fieldName) {
    // Map field names to schema columns
    const fieldMap = {
        'actionId': SCHEMA.ACTION_TRACKER.ACTION_ID,
        'meetingId': SCHEMA.ACTION_TRACKER.MEETING_ID,
        'meetingDate': SCHEMA.ACTION_TRACKER.MEETING_DATE,
        'plant': SCHEMA.ACTION_TRACKER.PLANT,
        'zone': SCHEMA.ACTION_TRACKER.ZONE,
        'systemTag': SCHEMA.ACTION_TRACKER.SYSTEM_TAG,
        'category': SCHEMA.ACTION_TRACKER.CATEGORY,
        'productionImpact': SCHEMA.ACTION_TRACKER.PRODUCTION_IMPACT,
        'issueDescription': SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION,
        'immediateAction': SCHEMA.ACTION_TRACKER.IMMEDIATE_ACTION,
        'responsible': SCHEMA.ACTION_TRACKER.RESPONSIBLE,
        'targetDate': SCHEMA.ACTION_TRACKER.TARGET_DATE,
        'productionRisk': SCHEMA.ACTION_TRACKER.PRODUCTION_RISK,
        'mocRequired': SCHEMA.ACTION_TRACKER.MOC_REQUIRED,
        'mocNumber': SCHEMA.ACTION_TRACKER.MOC_NUMBER,
        'workOrder': SCHEMA.ACTION_TRACKER.WORK_ORDER,
        'status': SCHEMA.ACTION_TRACKER.STATUS,
        'completionDate': SCHEMA.ACTION_TRACKER.COMPLETION_DATE,
        'rootCause': SCHEMA.ACTION_TRACKER.ROOT_CAUSE,
        'preventiveAction': SCHEMA.ACTION_TRACKER.PREVENTIVE_ACTION,
        'notes': SCHEMA.ACTION_TRACKER.NOTES
    };
    return fieldMap[fieldName] !== undefined ? fieldMap[fieldName] : -1;
}
// ============================================================================
// ACTION QUERIES
// ============================================================================
/**
 * Build a header -> index map (0-based) from a header row.
 * @param {Array} headers
 * @return {Object}
 */
function buildHeaderIndex_(headers) {
    const index = {};
    (headers || []).forEach((h, i) => {
        const key = String(h || '').trim();
        if (key)
            index[key] = i;
    });
    return index;
}
/**
 * Get zone name for a Zone Tracker sheet name using CONFIG.ZONE_SHEETS.
 * @param {string} sheetName
 * @return {string}
 */
function getZoneNameForSheet_(sheetName) {
    try {
        if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.ZONE_SHEETS) {
            for (const [zone, name] of Object.entries(CONFIG.ZONE_SHEETS)) {
                if (String(name || '') === String(sheetName || ''))
                    return zone;
            }
        }
    }
    catch (e) { }
    const name = String(sheetName || '');
    if (name.indexOf('East') >= 0)
        return 'East';
    if (name.indexOf('Central') >= 0)
        return 'Central';
    if (name.indexOf('South') >= 0)
        return 'South';
    if (name.indexOf('West') >= 0)
        return 'West';
    return '';
}
/**
 * Map a Zone Tracker row to an action object for reporting.
 * @param {Array} row
 * @param {Object} headerIndex
 * @param {string} zoneFallback
 * @return {Object}
 */
function zoneRowToAction_(row, headerIndex, zoneFallback) {
    const get = (name) => {
        const idx = headerIndex[name];
        return idx !== undefined ? row[idx] : '';
    };
    const actionId = get('Action ID') || '';
    const plant = get('Plant') || '';
    let zone = get('Zone') || zoneFallback || '';
    if (!zone && plant && typeof getZoneFromPlant === 'function') {
        zone = getZoneFromPlant(plant) || '';
    }
    const daysOpenRaw = get('Days Open');
    const daysOpen = (typeof daysOpenRaw === 'number' && !isNaN(daysOpenRaw)) ? daysOpenRaw :
        (daysOpenRaw !== null && daysOpenRaw !== undefined && String(daysOpenRaw).trim() !== '' && !isNaN(Number(daysOpenRaw))) ? Number(daysOpenRaw) :
            (typeof computeDaysOpenFromZoneRow_ === 'function' ? computeDaysOpenFromZoneRow_(headerIndex, row, actionId) : '');
    return {
        actionId: actionId,
        plant: plant,
        zone: zone,
        systemTag: get('System Tag'),
        category: get('Category'),
        subCategory: get('Sub-Category'),
        productionImpact: get('Production Impact'),
        productionRisk: get('Production Risk'),
        issueDescription: get('Issue Description'),
        immediateAction: get('Immediate Action'),
        correctiveAction: get('Corrective Action'),
        responsible: get('Responsible'),
        targetDate: get('Target Date'),
        status: get('Status'),
        priority: get('Priority'),
        daysOpen: daysOpen,
        roccSupport: get('ROCC Support'),
        operatorNotes: get('Operator Notes'),
        engineeringNotes: get('Engineering Notes'),
        roccStatus: get('ROCC Status'),
        roccNotes: get('ROCC Updates') || get('ROCC Mgmt Comments') || get('Notes'),
        notes: get('Notes'),
        dateEntered: get('Date Entered'),
        meetingDate: get('Meeting Date') || get('Date Entered'),
        completionDate: get('Completion Date')
    };
}
/**
 * Get all actions
 * @param {Object} options - Query options { plant, zone, status, limit }
 * @return {Array} Array of action objects
 */
function getAllActions(options = {}) {
    const actions = [];
    let zoneSheetNames = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.ZONE_SHEETS)
        ? Object.values(CONFIG.ZONE_SHEETS).filter(Boolean)
        : [];
    if (!zoneSheetNames.length && typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SHEET_NAMES) {
        zoneSheetNames = [
            CONFIG.SHEET_NAMES.EAST_ZONE,
            CONFIG.SHEET_NAMES.CENTRAL_ZONE,
            CONFIG.SHEET_NAMES.SOUTH_ZONE,
            CONFIG.SHEET_NAMES.WEST_ZONE
        ].filter(Boolean);
    }
    for (const sheetName of zoneSheetNames) {
        const sheet = getSheet(sheetName);
        if (!sheet)
            continue;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            continue;
        const lastCol = sheet.getLastColumn();
        const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
        const headers = data[0] || [];
        const headerIndex = buildHeaderIndex_(headers);
        const zoneFallback = getZoneNameForSheet_(sheetName);
        for (let i = 1; i < data.length; i++) {
            const action = zoneRowToAction_(data[i], headerIndex, zoneFallback);
            if (!action.actionId)
                continue;
            if (options.plant && action.plant !== options.plant)
                continue;
            if (options.zone && action.zone !== options.zone)
                continue;
            if (options.status && action.status !== options.status)
                continue;
            actions.push(action);
            if (options.limit && actions.length >= options.limit)
                return actions;
        }
    }
    return actions;
}
/**
 * Get open actions
 * @param {Object} options - Filter options { plant, zone }
 * @return {Array} Array of open actions
 */
function getOpenActions(options = {}) {
    return getAllActions({ ...options, status: 'Open' });
}
/**
 * Get actions by status
 * @param {string} status - Status to filter by
 * @param {Object} options - Additional filter options
 * @return {Array} Array of actions
 */
function getActionsByStatus(status, options = {}) {
    return getAllActions({ ...options, status });
}
/**
 * Get overdue actions
 * @param {Object} options - Filter options
 * @return {Array} Array of overdue actions
 */
function getOverdueActions(options = {}) {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    return getAllActions(options).filter(action => {
        if (action.status === 'Closed' || action.status === 'Cancelled')
            return false;
        if (!action.targetDate)
            return false;
        const targetDate = new Date(action.targetDate);
        targetDate.setHours(0, 0, 0, 0);
        return targetDate < today;
    });
}
/**
 * Get critical actions (High/Critical safety or production impact)
 * @param {Object} options - Filter options
 * @return {Array} Array of critical actions
 */
function getCriticalActions(options = {}) {
    return getAllActions(options).filter(action => {
        if (action.status === 'Closed' || action.status === 'Cancelled')
            return false;
        const criticalSafety = ['High', 'Critical'].includes(action.productionRisk);
        const criticalImpact = ['Major', 'Critical'].includes(action.productionImpact);
        return criticalSafety || criticalImpact;
    });
}
/**
 * Get actions for a specific meeting
 * @param {string} meetingId - Meeting ID
 * @return {Array} Array of actions linked to the meeting
 */
function getActionsForMeeting(meetingId) {
    const sheet = getActionTrackerSheet();
    const data = sheet.getDataRange().getValues();
    const actions = [];
    for (let i = 1; i < data.length; i++) {
        if (data[i][SCHEMA.ACTION_TRACKER.MEETING_ID] === meetingId) {
            actions.push(rowToAction(data[i]));
        }
    }
    return actions;
}
/**
 * Get actions for a plant
 * @param {string} plantName - Plant name
 * @param {boolean} [openOnly=false] - Only return open actions
 * @return {Array} Array of actions
 */
function getActionsForPlant(plantName, openOnly = false) {
    const options = { plant: plantName };
    return openOnly ? getOpenActions(options) : getAllActions(options);
}
/**
 * Backwards-compatible alias used by older helpers.
 * @param {string} plantName
 * @param {boolean=} openOnly
 * @return {Array}
 */
function getEntriesByPlant(plantName, openOnly = false) {
    return getActionsForPlant(plantName, openOnly);
}
/**
 * Backwards-compatible alias used by edit flows.
 * @param {string} actionId
 * @return {Object|null}
 */
function getEntryByActionId(actionId) {
    return getAction(actionId);
}
/**
 * Backwards-compatible alias used by ROCC modules.
 * @param {string} zoneName
 * @return {Sheet|null}
 */
function getZoneTrackerSheet(zoneName) {
    return getZoneSheet(zoneName);
}
/**
 * Get actions for a zone
 * @param {string} zoneName - Zone name
 * @param {boolean} [openOnly=false] - Only return open actions
 * @return {Array} Array of actions
 */
function getActionsForZone(zoneName, openOnly = false) {
    const options = { zone: zoneName };
    return openOnly ? getOpenActions(options) : getAllActions(options);
}
/**
 * Search actions by text
 * @param {string} searchText - Text to search for
 * @param {Object} options - Filter options
 * @return {Array} Array of matching actions
 */
function searchActions(searchText, options = {}) {
    const searchLower = searchText.toLowerCase();
    return getAllActions(options).filter(action => {
        const searchFields = [
            action.actionId,
            action.systemTag,
            action.issueDescription,
            action.immediateAction,
            action.responsible,
            action.notes
        ].join(' ').toLowerCase();
        return searchFields.includes(searchLower);
    });
}
// ============================================================================
// STATISTICS AND AGGREGATIONS
// ============================================================================
/**
 * Get action statistics
 * @param {Object} options - Filter options
 * @return {Object} Statistics object
 */
function getActionStatistics(options = {}) {
    const actions = getAllActions(options);
    const stats = {
        total: actions.length,
        open: 0,
        inProgress: 0,
        pendingReview: 0,
        onHold: 0,
        closed: 0,
        cancelled: 0,
        overdue: 0,
        critical: 0,
        closureRate: 0,
        activeCount: 0,
        byPlant: {},
        byZone: {},
        byCategory: {}
    };
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    actions.forEach(action => {
        // Status counts
        switch (action.status) {
            case 'Open':
                stats.open++;
                break;
            case 'In Progress':
                stats.inProgress++;
                break;
            case 'Pending Review':
                stats.pendingReview++;
                break;
            case 'On Hold':
                stats.onHold++;
                break;
            case 'Closed':
                stats.closed++;
                break;
            case 'Cancelled':
                stats.cancelled++;
                break;
        }
        // Overdue check
        if (action.status !== 'Closed' && action.status !== 'Cancelled' && action.targetDate) {
            const targetDate = new Date(action.targetDate);
            targetDate.setHours(0, 0, 0, 0);
            if (targetDate < today)
                stats.overdue++;
        }
        // Critical check
        if (['High', 'Critical'].includes(action.productionRisk) ||
            ['Major', 'Critical'].includes(action.productionImpact)) {
            if (action.status !== 'Closed' && action.status !== 'Cancelled') {
                stats.critical++;
            }
        }
        // By plant
        if (!stats.byPlant[action.plant])
            stats.byPlant[action.plant] = 0;
        stats.byPlant[action.plant]++;
        // By zone
        if (!stats.byZone[action.zone])
            stats.byZone[action.zone] = 0;
        stats.byZone[action.zone]++;
        // By category
        if (!stats.byCategory[action.category])
            stats.byCategory[action.category] = 0;
        stats.byCategory[action.category]++;
    });
    // Calculate derived metrics
    stats.closureRate = stats.total > 0
        ? Math.round((stats.closed / stats.total) * 100)
        : 0;
    stats.activeCount = stats.open + stats.inProgress + stats.pendingReview;
    return stats;
}
/**
 * Calculate Mean Time To Resolution (MTTR)
 * @param {Object} options - Filter options
 * @return {number} MTTR in days
 */
function calculateMTTR(options = {}) {
    const closedActions = getActionsByStatus('Closed', options);
    if (closedActions.length === 0)
        return 0;
    let totalDays = 0;
    let countWithDates = 0;
    closedActions.forEach(action => {
        if (action.meetingDate && action.completionDate) {
            const start = new Date(action.meetingDate);
            const end = new Date(action.completionDate);
            const days = Math.round((end.getTime() - start.getTime()) / (1000 * 60 * 60 * 24));
            if (days >= 0) {
                totalDays += days;
                countWithDates++;
            }
        }
    });
    return countWithDates > 0 ? Math.round(totalDays / countWithDates) : 0;
}
// ============================================================================
// MEETING CRUD OPERATIONS
// ============================================================================
/**
 * Create a new meeting
 * @param {Object} meetingData - Meeting data object
 * @return {Object} Result with meetingId
 */
function createMeeting(meetingData) {
    try {
        // Ensure Meeting Log has the expanded schema (Option B)
        if (typeof ensureMeetingLogSchema_ === 'function') {
            try {
                ensureMeetingLogSchema_();
            }
            catch (e) { }
        }
        // Validate
        const validation = validateMeeting(meetingData);
        if (!validation.valid) {
            return { success: false, errors: validation.errors };
        }
        // Normalize meeting date (accept string inputs from HTML date fields)
        if (meetingData.meetingDate && !(meetingData.meetingDate instanceof Date)) {
            const parsed = (typeof parseDateInputLocal === 'function')
                ? parseDateInputLocal(meetingData.meetingDate, true)
                : new Date(meetingData.meetingDate);
            if (parsed && !isNaN(parsed.getTime()))
                meetingData.meetingDate = parsed;
        }
        // Generate Meeting ID
        const meetingId = generateMeetingId(meetingData.plant, meetingData.meetingType, meetingData.meetingDate);
        meetingData.meetingId = meetingId;
        // Set defaults
        meetingData.zone = meetingData.zone || getZoneForPlant(meetingData.plant);
        meetingData.createdDate = new Date();
        meetingData.lastModified = new Date();
        // Convert to row
        const row = meetingToRow(meetingData);
        // Append to sheet
        const sheet = getMeetingLogSheet();
        sheet.appendRow(row);
        logMessage('INFO', `Created meeting: ${meetingId}`, { plant: meetingData.plant });
        return {
            success: true,
            meetingId: meetingId,
            message: `Meeting ${meetingId} created successfully`
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to create meeting', { error: error.message });
        return { success: false, error: error.message };
    }
}
/**
 * Get a meeting by ID
 * @param {string} meetingId - Meeting ID
 * @return {Object|null} Meeting object or null
 */
function getMeeting(meetingId) {
    const sheet = getMeetingLogSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
        if (data[i][SCHEMA.MEETING_LOG.MEETING_ID] === meetingId) {
            return rowToMeeting(data[i]);
        }
    }
    return null;
}
/**
 * Update a meeting
 * @param {string} meetingId - Meeting ID
 * @param {Object} updates - Fields to update
 * @return {Object} Result
 */
function updateMeeting(meetingId, updates) {
    try {
        if (typeof ensureMeetingLogSchema_ === 'function') {
            try {
                ensureMeetingLogSchema_();
            }
            catch (e) { }
        }
        const sheet = getMeetingLogSheet();
        const data = sheet.getDataRange().getValues();
        let rowIndex = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][SCHEMA.MEETING_LOG.MEETING_ID] === meetingId) {
                rowIndex = i + 1;
                break;
            }
        }
        if (rowIndex === -1) {
            return { success: false, error: 'Meeting not found' };
        }
        // Update last modified
        updates.lastModified = new Date();
        // Apply updates
        const meetingFieldMap = {
            meetingDate: SCHEMA.MEETING_LOG.MEETING_DATE,
            attendees: SCHEMA.MEETING_LOG.ATTENDEES,
            notes: SCHEMA.MEETING_LOG.NOTES,
            outageTarPlanning: SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING,
            // Option B fields
            noAttendees: SCHEMA.MEETING_LOG.NO_ATTENDEES,
            agendaTopics: SCHEMA.MEETING_LOG.AGENDA_TOPICS,
            issuesResolved: SCHEMA.MEETING_LOG.ISSUES_RESOLVED,
            issuesUpdated: SCHEMA.MEETING_LOG.ISSUES_UPDATED,
            issuesOpened: SCHEMA.MEETING_LOG.ISSUES_OPENED,
            totalIssues: SCHEMA.MEETING_LOG.TOTAL_ISSUES,
            actionItems: SCHEMA.MEETING_LOG.ACTION_ITEMS,
            prevMeetingId: SCHEMA.MEETING_LOG.PREV_MEETING_ID,
            prevMeetingSummary: SCHEMA.MEETING_LOG.PREV_MEETING_SUMMARY,
            safetyMoment: SCHEMA.MEETING_LOG.SAFETY_MOMENT,
            lastModified: SCHEMA.MEETING_LOG.LAST_MODIFIED
        };
        for (let field in updates) {
            if (meetingFieldMap[field] !== undefined) {
                let value = updates[field];
                if (Array.isArray(value))
                    value = value.join(', ');
                if (field === 'noAttendees')
                    value = value ? 'Yes' : '';
                // Format TAR/Outage planning from JSON to readable text
                if (field === 'outageTarPlanning' && typeof formatOutageTarPlanningForSheet_ === 'function') {
                    value = formatOutageTarPlanningForSheet_(value);
                }
                sheet.getRange(rowIndex, meetingFieldMap[field] + 1).setValue(value);
            }
        }
        logMessage('INFO', `Updated meeting: ${meetingId}`);
        return {
            success: true,
            meetingId: meetingId
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to update meeting', { error: error.message });
        return { success: false, error: error.message };
    }
}
/**
 * Get all meetings
 * @param {Object} options - Filter options
 * @return {Array} Array of meetings
 */
function getAllMeetings(options = {}) {
    const sheet = getMeetingLogSheet();
    const data = sheet.getDataRange().getValues();
    const meetings = [];
    for (let i = 1; i < data.length; i++) {
        const meeting = rowToMeeting(data[i]);
        if (options.plant && meeting.plant !== options.plant)
            continue;
        if (options.zone && meeting.zone !== options.zone)
            continue;
        if (options.meetingType && meeting.meetingType !== options.meetingType)
            continue;
        meetings.push(meeting);
    }
    return meetings;
}
function getRecentMeetings(count = 10) {
    try {
        const meetings = getAllMeetings() || [];
        meetings.sort((a, b) => new Date(b.meetingDate).getTime() - new Date(a.meetingDate).getTime());
        return meetings.slice(0, count);
    }
    catch (e) {
        return [];
    }
}
// ============================================================================
// CASCADING DROPDOWN SUPPORT
// ============================================================================
/**
 * Get responsible person names by responsibility type
 * Used for cascading dropdown in forms
 * @param {string} responsibilityType - Type (ROCC, SIO Process Engineer, Zone Engineer, etc.)
 * @return {Array} Array of names matching that type
 */
function getResponsibleNamesByType(responsibilityType) {
    if (!responsibilityType)
        return [];
    // Performance: cache results (Reference Data reads can be slow and this is called frequently by forms).
    const key = `responsibleNames:${String(responsibilityType).trim()}`;
    const compute = () => {
        const sheet = getSheet(CONFIG.SHEET_NAMES.REFERENCE_DATA);
        if (!sheet || sheet.getLastRow() < 2) {
            // Return default names if Reference Data sheet doesn't exist yet
            return getDefaultNamesForType(responsibilityType);
        }
        const data = sheet.getDataRange().getValues();
        const set = new Set();
        // Reference Data columns: Type (0), Name (1), Email (2), Zone (3), Plant (4), Active (5)
        for (let i = 1; i < data.length; i++) {
            const type = data[i][0];
            const name = data[i][1];
            const active = data[i][5];
            // Match type and ensure active
            if (type === responsibilityType && (active === true || active === 'Yes' || active === 'TRUE')) {
                if (name && String(name).trim()) {
                    set.add(String(name).trim());
                }
            }
        }
        const names = Array.from(set).sort();
        // If no names found in Reference Data, return defaults
        if (names.length === 0) {
            return getDefaultNamesForType(responsibilityType);
        }
        return names;
    };
    try {
        if (typeof getOrCache === 'function') {
            return getOrCache(key, compute, 300) || [];
        }
    }
    catch (e) { }
    return compute();
}
/**
 * Get default names for a responsibility type
 * Used when Reference Data hasn't been populated yet
 * @param {string} type - Responsibility type
 * @return {Array} Default names
 */
function getDefaultNamesForType(type) {
    const defaults = {
        'ROCC': ['ROCC Shift 1', 'ROCC Shift 2', 'ROCC Shift 3'],
        'SIO Process Engineer': ['SIO Process Engineer - Day', 'SIO Process Engineer - Evening'],
        'Zone Engineer': ['Zone Engineer - East', 'Zone Engineer - Central', 'Zone Engineer - South', 'Zone Engineer - West'],
        'AFF': ['AFF Engineer 1', 'AFF Engineer 2'],
        'Controls': ['Controls Engineer 1', 'Controls Engineer 2'],
        'Maintenance/Reliability': ['Maintenance Supervisor', 'Reliability Engineer']
    };
    return defaults[type] || ['(Add personnel in Reference Data sheet)'];
}
/**
 * Get all active personnel from Reference Data
 * Cached for 5 minutes to improve form load performance
 * @return {Array} Array of personnel objects
 */
function getAllActivePersonnel() {
    const key = 'activePersonnelList';
    const compute = () => {
        const sheet = getSheet(CONFIG.SHEET_NAMES.REFERENCE_DATA);
        if (!sheet || sheet.getLastRow() < 2)
            return [];
        const data = sheet.getDataRange().getValues();
        const personnel = [];
        for (let i = 1; i < data.length; i++) {
            const active = data[i][5];
            if (active === true || active === 'Yes' || active === 'TRUE') {
                personnel.push({
                    type: data[i][0],
                    name: data[i][1],
                    email: data[i][2],
                    zone: data[i][3],
                    plant: data[i][4]
                });
            }
        }
        return personnel;
    };
    // Use cache if available (5-minute TTL)
    try {
        if (typeof getOrCache === 'function') {
            return getOrCache(key, compute, 300) || [];
        }
    }
    catch (e) { }
    return compute();
}
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testDataAccess() {
    console.log('=== DATA ACCESS TEST ===');
    // Initialize validation
    initializeValidation();
    // Test create action
    console.log('\n--- Create Action Test ---');
    const testAction = {
        plant: 'Bozrah',
        systemTag: 'N2-COMP-01',
        category: 'Equipment Failure',
        productionImpact: 'Minor',
        issueDescription: 'Test issue - compressor showing elevated vibration readings',
        immediateAction: 'Monitoring closely, scheduled for inspection',
        responsible: 'Test Engineer',
        targetDate: new Date(Date.now() + 7 * 24 * 60 * 60 * 1000),
        productionRisk: 'Low',
        mocRequired: 'No'
    };
    const createResult = createAction(testAction);
    console.log('Create result:', createResult);
    if (createResult.success) {
        // Test read
        const action = getAction(createResult.actionId);
        console.log('Read action:', action ? 'Found' : 'Not found');
        // Test update
        const updateResult = updateAction(createResult.actionId, { status: 'In Progress' });
        console.log('Update result:', updateResult);
    }
    // Test statistics
    console.log('\n--- Statistics Test ---');
    const stats = getActionStatistics();
    console.log('Total actions:', stats.total);
    console.log('Open actions:', stats.open);
    console.log('Overdue:', stats.overdue);
    console.log('Closure rate:', stats.closureRate + '%');
    // Test queries
    console.log('\n--- Query Tests ---');
    console.log('Open actions:', getOpenActions().length);
    console.log('Overdue actions:', getOverdueActions().length);
    console.log('Critical actions:', getCriticalActions().length);
    console.log('\n=== TEST COMPLETE ===');
}
