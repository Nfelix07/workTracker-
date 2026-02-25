/**
 * ============================================================================
 * ZONEDASHBOARDS.GS - ZONE DASHBOARD SHEETS (ENGINEER PLANT VIEW)
 * ============================================================================
 * Creates and maintains zone-specific dashboard tabs that let engineers:
 * - select a plant (zone is fixed by the dashboard sheet)
 * - view KPIs and an action list filtered to that plant/zone
 * - add/update items via existing forms and menu-driven actions
 *
 * NOTE: These dashboards are formula-driven views of the Action Tracker.
 * Editing should be done via the existing forms / menu actions.
 *
 * @version 1.0.0
 * @requires Config.gs, DataAccess.gs, Schema.gs
 * ============================================================================
 */
const ZONE_DASHBOARD_SHEETS = [
    { zone: 'East', sheetName: 'East Zone Dashboard' },
    { zone: 'Central', sheetName: 'Central Zone Dashboard' },
    { zone: 'South', sheetName: 'South Zone Dashboard' },
    { zone: 'West', sheetName: 'West Zone Dashboard' }
];
const ZONE_DASHBOARD_LAYOUT = {
    PLANT_CELL_A1: 'B2',
    LAST_REFRESH_CELL_A1: 'E2',
    KPI_OPEN_CELL_A1: 'B4',
    KPI_OVERDUE_CELL_A1: 'E4',
    KPI_CRITICAL_CELL_A1: 'H4',
    KPI_AVG_DAYS_OPEN_CELL_A1: 'B5',
    KPI_CLOSED_MTD_CELL_A1: 'E5',
    KPI_CLOSURE_RATE_CELL_A1: 'H5',
    KPI_ROCC_CELL_A1: 'B6',
    TABLE_HEADER_ROW: 8,
    TABLE_START_CELL_A1: 'B9',
    TABLE_COLS: 31,
    // Hidden range used for zone plant list lookups. Keep it far right so the action table spill never collides.
    ZONE_PLANTS_START_CELL_A1: 'ZZ2'
};
function setupZoneDashboards() {
    const ss = getSpreadsheet();
    ZONE_DASHBOARD_SHEETS.forEach(({ zone, sheetName }) => {
        const sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
        setupZoneDashboard_(sheet, zone);
    });
    ensureZoneDashboardEditTrigger_();
}
function refreshZoneDashboards() {
    const ss = getSpreadsheet();
    ZONE_DASHBOARD_SHEETS.forEach(({ sheetName }) => {
        const sheet = ss.getSheetByName(sheetName);
        if (sheet) {
            const zone = getZoneForDashboardSheet_(sheetName);
            if (zone) {
                setupZoneDashboard_(sheet, zone);
            }
        }
    });
}
/**
 * Refresh a specific zone's dashboard by zone name (e.g., 'East', 'Central', etc.)
 * Updates the formula range to include new rows, then refreshes checkboxes.
 * @param {string} zoneName - Zone name (East, Central, South, West)
 */
function refreshZoneDashboardForZone(zoneName) {
    if (!zoneName) return;
    const ss = getSpreadsheet();
    const cfg = ZONE_DASHBOARD_SHEETS.find(z => z.zone === zoneName);
    if (!cfg) return;
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return;

    // Update the formula range to include any new rows in the Zone Tracker
    try {
        updateDashboardFormulaRange_(sheet, zoneName);
    } catch (e) {
        // Non-fatal: fall back to fast refresh
        console.log('Formula range update failed:', e && e.message ? e.message : e);
    }

    // Use the fast refresh to update checkboxes
    refreshZoneDashboardOnPlantChangeFast_(sheet);
}

/**
 * Update the dashboard FILTER formula to include the current row count from Zone Tracker.
 * This ensures new rows added to the tracker appear in the dashboard.
 * @param {Sheet} dashboardSheet - The zone dashboard sheet
 * @param {string} zoneName - Zone name (East, Central, South, West)
 */
function updateDashboardFormulaRange_(dashboardSheet, zoneName) {
    if (!dashboardSheet || !zoneName) return;

    // Find the Zone Tracker sheet
    const trackerSheetName = zoneName + ' Zone Tracker';
    const ss = dashboardSheet.getParent();
    const trackerSheet = ss.getSheetByName(trackerSheetName);
    if (!trackerSheet) return;

    // Get current row count from tracker (with buffer for new entries)
    const trackerLastRow = Math.max(2, trackerSheet.getLastRow());
    const newEndRow = trackerLastRow + 100; // Buffer for future entries

    // Get the current formula from the table start cell
    const tableStartCell = dashboardSheet.getRange(ZONE_DASHBOARD_LAYOUT.TABLE_START_CELL_A1);
    const currentFormula = tableStartCell.getFormula();
    if (!currentFormula) return;

    // Update the row numbers in the formula (e.g., A2:AO500 -> A2:AO600)
    // Match patterns like :X500 or :XX500 or :XXX500 and replace the number
    const updatedFormula = currentFormula.replace(/:([A-Z]+)(\d+)/g, function(match, col, row) {
        const oldRow = parseInt(row, 10);
        // Only update if the new end row is larger
        if (newEndRow > oldRow) {
            return ':' + col + newEndRow;
        }
        return match;
    });

    // Only set if formula actually changed
    if (updatedFormula !== currentFormula) {
        tableStartCell.setFormula(updatedFormula);
        SpreadsheetApp.flush();
    }
}
function refreshActiveZoneDashboard() {
    const sheet = SpreadsheetApp.getActiveSheet();
    if (!isZoneDashboardSheet_(sheet.getName())) {
        SpreadsheetApp.getUi().alert('Not a Zone Dashboard', 'Please open one of the Zone Dashboard tabs first (East/Central/South/West).', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    const zone = getZoneForDashboardSheet_(sheet.getName());
    if (!zone) {
        SpreadsheetApp.getUi().alert('Could not determine zone for this dashboard sheet.');
        return;
    }
    setupZoneDashboard_(sheet, zone);
    ensureZoneDashboardEditTrigger_();
    SpreadsheetApp.getActiveSpreadsheet().toast('Zone dashboard rebuilt/refreshed', 'Success', 3);
}
function handleZoneDashboardEditClick(e) {
    try {
        // Check if plant dropdown changed - refresh dashboard
        if (e && e.range) {
            const range = e.range;
            const sheet = range.getSheet();
            const sheetName = sheet.getName();
            if (isZoneDashboardSheet_(sheetName)) {
                const row = range.getRow();
                const col = range.getColumn();
                // Check plant dropdown (B2)
                const plantCellRange = sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1);
                const plantCellRow = plantCellRange.getRow();
                const plantCellCol = plantCellRange.getColumn();
                // If plant dropdown changed, refresh the dashboard
                if (row === plantCellRow && col === plantCellCol) {
                    const zone = getZoneForDashboardSheet_(sheetName);
                    if (zone) {
                        // Ultra-fast path: do NOT rebuild formulas or re-scan the table.
                        // Just reset the Edit checkbox column so it matches the new spill results quickly.
                        refreshZoneDashboardOnPlantChangeFast_(sheet);
                        return;
                    }
                }
            }
        }
        // Otherwise handle checkbox clicks
        handleZoneDashboardEditClick_(e);
    }
    catch (err) {
        console.log('Zone dashboard onEdit error:', err && err.message ? err.message : String(err));
    }
}
/**
 * Fast refresh for plant dropdown changes (B2) on Zone Dashboards.
 *
 * Goal: keep plant switching snappy.
 * - Do NOT touch KPI/table formulas (they reference B2 and recalc automatically).
 * - Do NOT re-scan Action IDs or reformat the whole table.
 * - Just ensure the Edit checkbox column exists and is cleared (unchecked).
 *
 * OPTIMIZED: Batch all operations, minimal reads. Small flush+delay to ensure formulas recalc.
 */
function refreshZoneDashboardOnPlantChangeFast_(sheet) {
    try {
        if (!sheet) return;

        // Flush to ensure any pending writes are committed before we read formula results
        try {
            SpreadsheetApp.flush();
        } catch (e) { }

        // Force formula recalculation by touching the table formula cell
        // The main data table starts at row 9, column B (Action ID column)
        // We need to re-apply the formula to force recalc
        const tableStartRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW + 1;
        const tableFormulaCol = 2; // Column B (Action ID) is typically where FILTER formula lives
        try {
            const formulaCell = sheet.getRange(tableStartRow, tableFormulaCol);
            const formula = formulaCell.getFormula();
            if (formula) {
                // Re-set the same formula to force recalculation
                formulaCell.setFormula(formula);
                SpreadsheetApp.flush();
            }
        } catch (e) {
            // Non-fatal: formula refresh failed
        }

        const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
        const dataStartRow = headerRow + 1;
        const maxDataRows = 200; // Reasonable max for dashboard display

        // Cache header lookup (only read once, reuse column positions)
        const lastCol = Math.max(2, sheet.getLastColumn());
        const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0] || [];

        let actionIdDashboardCol = 2; // default
        for (let c = 0; c < headers.length; c++) {
            const h = String(headers[c] || '').trim().toLowerCase();
            if (h === 'action id' || h === 'actionid') {
                actionIdDashboardCol = c + 1;
                break;
            }
        }

        // Optimized: Check if formula has calculated, only sleep if needed
        const testSample = sheet.getRange(dataStartRow, actionIdDashboardCol, Math.min(5, maxDataRows), 1).getValues();
        let hasData = false;
        for (let i = 0; i < testSample.length; i++) {
            const val = testSample[i][0];
            if (val && String(val).trim() && /^[A-Z0-9-]+/.test(String(val).trim())) {
                hasData = true;
                break;
            }
        }
        if (!hasData) {
            // Wait only if formula hasn't calculated yet (200ms vs 400ms unconditional)
            Utilities.sleep(200);
            SpreadsheetApp.flush();
        }

        // Read action IDs after formulas have recalculated
        const idValues = sheet.getRange(dataStartRow, actionIdDashboardCol, maxDataRows, 1).getValues();
        let rowCount = 0;
        for (let i = 0; i < idValues.length; i++) {
            const s = String(idValues[i][0] || '').trim();
            if (!s || /^no matching actions/i.test(s)) break;
            if (/^[A-Z0-9-]+/.test(s)) rowCount++;
            else break;
        }

        // BATCH all checkbox operations in ONE call chain
        if (rowCount > 0) {
            // Create array of FALSE values for batch write
            const falseValues = new Array(rowCount).fill([false]);
            const editRange = sheet.getRange(dataStartRow, 1, rowCount, 1);

            // Single batch: set checkboxes + clear + format in one go
            editRange
                .insertCheckboxes()
                .setValues(falseValues)
                .setBackground('#e3f2fd')
                .setHorizontalAlignment('center')
                .setVerticalAlignment('middle');
        }

        // Clear below in ONE operation (only if needed)
        if (rowCount < maxDataRows) {
            const clearCount = maxDataRows - rowCount;
            const below = sheet.getRange(dataStartRow + rowCount, 1, clearCount, 1);
            below.clearContent().clearDataValidations().setBackground(null);
        }

        // Update timestamp (cheap operation)
        try {
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.LAST_REFRESH_CELL_A1).setValue(new Date());
        } catch (e) { }
    }
    catch (err) {
        console.log('refreshZoneDashboardOnPlantChangeFast_ error:', err && err.message ? err.message : String(err));
    }
}
function openEastZoneDashboard() { openZoneDashboard_('East'); }
function openCentralZoneDashboard() { openZoneDashboard_('Central'); }
function openSouthZoneDashboard() { openZoneDashboard_('South'); }
function openWestZoneDashboard() { openZoneDashboard_('West'); }
function openZoneDashboard_(zoneName) {
    const ss = getSpreadsheet();
    const cfg = ZONE_DASHBOARD_SHEETS.find(z => z.zone === zoneName);
    if (!cfg)
        throw new Error('Unknown zone: ' + zoneName);
    const sheet = ss.getSheetByName(cfg.sheetName) || ss.insertSheet(cfg.sheetName);
    setupZoneDashboard_(sheet, zoneName);
    ss.setActiveSheet(sheet);
}
function addIssueForSelectedDashboardPlant() {
    const sheet = SpreadsheetApp.getActiveSheet();
    if (!isZoneDashboardSheet_(sheet.getName())) {
        SpreadsheetApp.getUi().alert('Not a Zone Dashboard', 'Open a Zone Dashboard tab and select a plant first.', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    const plant = String(sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1).getValue() || '').trim();
    if (!plant || plant === 'All') {
        SpreadsheetApp.getUi().alert('Select a Plant', 'Please choose a specific plant (not "All") in the Plant dropdown before adding an issue.', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    openQuickEntryForPlant(plant);
}
/**
 * Set tab colors for zone dashboards based on configured zone colors
 * and hide tracker sheets (Action Tracker + Zone Trackers).
 * Safe to rerun; ignores missing sheets.
 */
function applyZoneTabColorsAndHideTrackers() {
    const ss = getSpreadsheet();
    // Color dashboards
    try {
        ZONE_DASHBOARD_SHEETS.forEach(({ zone, sheetName }) => {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet)
                return;
            const zoneCfg = (typeof ZONES !== 'undefined' && ZONES && ZONES[zone]) ? ZONES[zone] : null;
            const color = zoneCfg && (zoneCfg.color || zoneCfg.primaryColor) ? (zoneCfg.color || zoneCfg.primaryColor) : '#006272';
            try {
                sheet.setTabColor(color);
            }
            catch (e) { }
        });
    }
    catch (e) {
        // non-fatal
    }
    // Hide tracker sheets (action + zone trackers)
    const trackerSheets = [
        SHEET_NAMES.ACTION_TRACKER,
        SHEET_NAMES.EAST_ZONE,
        SHEET_NAMES.CENTRAL_ZONE,
        SHEET_NAMES.SOUTH_ZONE,
        SHEET_NAMES.WEST_ZONE
    ];
    trackerSheets.forEach(name => {
        try {
            const sh = ss.getSheetByName(name);
            if (sh)
                sh.hideSheet();
        }
        catch (e) {
            // ignore
        }
    });
    // Optionally color the hidden tracker tabs as well (harmless if hidden)
    try {
        [
            { zone: 'East', sheetName: SHEET_NAMES.EAST_ZONE },
            { zone: 'Central', sheetName: SHEET_NAMES.CENTRAL_ZONE },
            { zone: 'South', sheetName: SHEET_NAMES.SOUTH_ZONE },
            { zone: 'West', sheetName: SHEET_NAMES.WEST_ZONE }
        ].forEach(({ zone, sheetName }) => {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet)
                return;
            const zoneCfg = (typeof ZONES !== 'undefined' && ZONES && ZONES[zone]) ? ZONES[zone] : null;
            const color = zoneCfg && (zoneCfg.color || zoneCfg.primaryColor) ? (zoneCfg.color || zoneCfg.primaryColor) : '#006272';
            try {
                sheet.setTabColor(color);
            }
            catch (e) { }
        });
    }
    catch (e) {
        // ignore
    }
    try {
        SpreadsheetApp.getActiveSpreadsheet().toast('Tabs colored and trackers hidden', 'Done', 3);
    }
    catch (e) { }
}
function validateZoneDashboards() {
    const ss = getSpreadsheet();
    const results = [];
    let pass = 0;
    let fail = 0;
    ZONE_DASHBOARD_SHEETS.forEach(({ sheetName }) => {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            results.push({ sheet: sheetName, ok: false, issue: 'Sheet missing' });
            fail++;
            return;
        }
        const plantDv = sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1).getDataValidation();
        const kpiFormulas = [
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OPEN_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OVERDUE_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CRITICAL_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_AVG_DAYS_OPEN_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSED_MTD_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSURE_RATE_CELL_A1).getFormula(),
            sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_ROCC_CELL_A1).getFormula()
        ];
        const tableFormula = sheet.getRange(ZONE_DASHBOARD_LAYOUT.TABLE_START_CELL_A1).getFormula();
        const ok = !!plantDv && kpiFormulas.every(f => !!f) && !!tableFormula;
        if (ok) {
            results.push({ sheet: sheetName, ok: true });
            pass++;
        }
        else {
            const issues = [];
            if (!plantDv)
                issues.push('Plant dropdown missing');
            if (kpiFormulas.some(f => !f))
                issues.push('One or more KPI formulas missing');
            if (!tableFormula)
                issues.push('Action list formula missing');
            results.push({ sheet: sheetName, ok: false, issue: issues.join('; ') });
            fail++;
        }
    });
    const summary = { pass, fail, results };
    try {
        const msg = results
            .map(r => (r.ok ? '✓ ' : '✗ ') + r.sheet + (r.issue ? ' - ' + r.issue : ''))
            .join('\n');
        SpreadsheetApp.getUi().alert('Zone Dashboard Validation', msg, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    catch (e) {
        console.log(summary);
    }
    return summary;
}
// ============================================================================
// INTERNALS
// ============================================================================
function setupZoneDashboard_(sheet, zoneName) {
    const actionSheetName = resolveZoneTrackerSheetName_(zoneName); // use zone tracker as source
    const actionSheet = getSheet(actionSheetName);
    if (!actionSheet) {
        throw new Error('Zone Tracker sheet not found. Cannot build dashboards.');
    }
    // Determine how many tracker columns to display on the dashboard.
    // Mirror the tracker sheet's header width (all columns that have a header),
    // and ignore formatting-only trailing columns.
    const rawLastCol = Math.max(1, actionSheet.getLastColumn());
    const lastRow = Math.max(2, actionSheet.getLastRow()); // include header + at least one data row
    const rawHeaders = actionSheet.getRange(1, 1, 1, rawLastCol).getValues()[0] || [];
    const headerColCount = Math.max(1, getLastNonEmptyHeaderCol_(rawHeaders));
    const actionHeaders = rawHeaders.slice(0, headerColCount);
    const lastCol = headerColCount;
    // Build header map once for efficient lookups (optimization)
    const headerMap = buildHeaderMap_(actionHeaders);
    // Find column indices using the pre-built map
    // Note: Fallback indices match new 52-column schema
    const actionIdCol = findColumnFromMap_(headerMap, ['action id', 'actionid'], fallbackSchemaCol_('ACTION_ID', 1));
    const plantCol = findColumnFromMap_(headerMap, ['plant'], fallbackSchemaCol_('PLANT', 4));
    const statusCol = findColumnFromMap_(headerMap, ['status'], fallbackSchemaCol_('STATUS', 17));
    const completionDateCol = findColumnFromMap_(headerMap, ['completion date', 'closed date', 'date closed'], fallbackSchemaCol_('COMPLETION_DATE', 19));
    const productionRiskCol = findColumnFromMap_(headerMap, ['production risk', 'safety risk'], fallbackSchemaCol_('PRODUCTION_RISK', 48));
    const productionImpactCol = findColumnFromMap_(headerMap, ['production impact'], fallbackSchemaCol_('PRODUCTION_IMPACT', 10));
    const roccSupportCol = findColumnFromMap_(headerMap, ['rocc support', 'rocc visibility', 'rocc escalation'], fallbackSchemaCol_('ROCC_SUPPORT', 37));
    const daysOpenCol = findColumnFromMap_(headerMap, ['days open', 'daysopen'], fallbackSchemaCol_('DAYS_OPEN', 29));
    const overdueCol = findColumnFromMap_(headerMap, ['overdue flag', 'overdue', 'is overdue'], fallbackSchemaCol_('OVERDUE_FLAG', 30));
    // Convert to column letters for formula building
    const plantColLetter = colToLetter_(plantCol);
    const statusColLetter = colToLetter_(statusCol);
    const completionDateColLetter = colToLetter_(completionDateCol);
    const productionRiskColLetter = colToLetter_(productionRiskCol);
    const productionImpactColLetter = colToLetter_(productionImpactCol);
    const roccSupportColLetter = colToLetter_(roccSupportCol);
    const daysOpenColLetter = colToLetter_(daysOpenCol);
    const overdueColLetter = colToLetter_(overdueCol);
    const actionIdColLetter = colToLetter_(actionIdCol);
    const lastColLetter = colToLetter_(lastCol);
    const zoneCfg = getZoneConfig(zoneName);
    const zoneColor = zoneCfg && zoneCfg.color ? zoneCfg.color : '#006272';
    const plants = getZonePlantsForDashboard_(zoneName);
    const plantOptions = ['All'].concat(plants);
    sheet.getRange('A1:H1').breakApart();
    sheet.getRange('A1:H1').mergeAcross();
    sheet.getRange('A1').setValue('📍 ' + zoneName + ' Zone Dashboard');
    sheet.getRange('A1:H1')
        .setBackground(zoneColor)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setFontSize(16)
        .setHorizontalAlignment('left')
        .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 34);
    // Batch set values for row 2
    const row2Values = [
        ['Plant:', '', '', 'Last Refreshed:', '', 'Zone:', zoneName, '']
    ];
    sheet.getRange(2, 1, 1, 8).setValues(row2Values);
    sheet.getRangeList(['A2', 'D2', 'F2', 'G2']).setFontWeight('bold');
    const plantCell = sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1);
    // Plant filter dropdown (All + zone plants)
    // - Keep strict validation so users can’t type mismatched plant names (which breaks filtering).
    // - If current value is missing/invalid (e.g., plant renamed), default back to "All".
    const currentPlantRaw = String(plantCell.getValue() || '').trim();
    const normalizedCurrent = currentPlantRaw;
    const isValidCurrent = !normalizedCurrent ||
        normalizedCurrent === 'All' ||
        plants.some(p => String(p).trim().toLowerCase() === normalizedCurrent.toLowerCase());
    if (!isValidCurrent) {
        plantCell.setValue('All');
    }
    else if (!normalizedCurrent) {
        plantCell.setValue('All');
    }
    try {
        const dv = SpreadsheetApp.newDataValidation()
            .requireValueInList(plantOptions, true)
            .setAllowInvalid(false)
            .setHelpText('Select a plant to filter this zone dashboard (or "All").')
            .build();
        plantCell.setDataValidation(dv);
    }
    catch (e) {
        // Non-fatal; dashboard still works with free-text filtering.
    }
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.LAST_REFRESH_CELL_A1).setValue(new Date());
    writeZonePlantsList_(sheet, plants);
    // Clear row 3 (legacy sort dropdown removal)
    sheet.getRange('A3:H3').clearContent().clearDataValidations().setBackground('#ffffff');
    // Batch set KPI labels
    const kpiLabels = [
        ['Open Items', '', '', 'Overdue Items', '', '', 'Critical Items', ''],
        ['Avg Days Open', '', '', 'Closed This Month', '', '', 'Closure Rate %', ''],
        ['ROCC Items', '', '', '', '', '', '', '']
    ];
    sheet.getRange(4, 1, 3, 8).setValues(kpiLabels);
    sheet.getRangeList(['A4', 'D4', 'G4', 'A5', 'D5', 'G5', 'A6']).setFontWeight('bold');
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OPEN_CELL_A1)
        .setFormula(buildOpenIssuesFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OVERDUE_CELL_A1)
        .setFormula(buildOverdueItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, overdueColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CRITICAL_CELL_A1)
        .setFormula(buildCriticalItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, productionRiskColLetter, productionImpactColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_AVG_DAYS_OPEN_CELL_A1)
        .setFormula(buildAvgDaysOpenFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, daysOpenColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSED_MTD_CELL_A1)
        .setFormula(buildClosedThisMonthFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSURE_RATE_CELL_A1)
        .setFormula(buildClosureRateFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow));
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_ROCC_CELL_A1)
        .setFormula(buildRoccItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, roccSupportColLetter, lastRow));
    const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
    sheet.getRange('A2:H6').setVerticalAlignment('middle');
    sheet.getRange('A2:H2').setBackground('#ffffff');
    sheet.getRange('A4:H6').setBackground('#f8f9fa').setBorder(true, true, true, true, true, true);
    sheet.getRangeList(['B4', 'E4', 'H4', 'B5', 'E5', 'B6', 'H5']).setFontSize(18).setFontWeight('bold');
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSURE_RATE_CELL_A1).setNumberFormat('0.0%');
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_AVG_DAYS_OPEN_CELL_A1).setNumberFormat('0.0');
    sheet.getRange('A7:H7').breakApart();
    sheet.getRange('A7:H7').mergeAcross();
    sheet.getRange('A7').setValue('Tip: select an action row below, then use the menu (Edit Selected Row / Quick Edit) to update it.');
    sheet.getRange('A7').setFontSize(10).setFontColor('#555555');
    sheet.setRowHeight(7, 18);
    sheet.setRowHeight(headerRow, 24);
    const tableHeaders = actionHeaders;
    const dataStartRow = headerRow + 1;
    const clearRows = Math.min(1000, Math.max(1, sheet.getMaxRows() - dataStartRow + 1));
    sheet.getRange(dataStartRow, 1, clearRows, tableHeaders.length + 1).clearContent();
    sheet.getRange(headerRow, 1).setValue('Edit');
    sheet.getRange(headerRow, 2, 1, tableHeaders.length).setValues([tableHeaders]);
    sheet.getRange(headerRow, 1, 1, tableHeaders.length + 1)
        .setBackground(zoneColor)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    sheet.setColumnWidth(1, 70);
    // Clear all formatting and content from data area first (batch operations)
    const dataRange = sheet.getRange(dataStartRow, 1, clearRows, tableHeaders.length + 1);
    dataRange.clearContent().clearFormat().clearDataValidations();
    // Reset to default formatting (single call)
    dataRange
        .setBackground(null)
        .setFontWeight('normal')
        .setFontStyle('normal')
        .setFontColor(null)
        .setHorizontalAlignment('left')
        .setVerticalAlignment('bottom');
    // Set the action table formula after clearing so it is not wiped out
    sheet.getRange(ZONE_DASHBOARD_LAYOUT.TABLE_START_CELL_A1).setFormula(buildFullActionTableFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, lastColLetter, plantColLetter, lastRow));
    // Single flush before formula calculation
    SpreadsheetApp.flush();
    // Minimal sleep - formulas typically calculate quickly after flush
    Utilities.sleep(150);
    const actionIdDashboardCol = actionIdCol + 1;
    // Optimize: Limit scan to reasonable size, check actual data first
    // Start with smaller scan, expand if needed
    const initialScan = Math.min(500, clearRows);
    let idValues = sheet.getRange(dataStartRow, actionIdDashboardCol, initialScan, 1).getValues();
    let rowCount = 0;
    let foundEmpty = false;
    for (let i = 0; i < idValues.length; i++) {
        const raw = idValues[i][0];
        const s = raw === null || raw === undefined ? '' : String(raw).trim();
        if (!s) {
            foundEmpty = true;
            break;
        }
        if (/^no matching actions/i.test(s)) {
            foundEmpty = true;
            break;
        }
        // Only count rows with valid Action IDs (format: E-PLNT-YY-NNNN or similar)
        if (/^[A-Z0-9-]+/.test(s)) {
            rowCount++;
        }
        else {
            foundEmpty = true;
            break; // Stop at first non-Action-ID row
        }
    }
    // If we hit the limit and didn't find empty, scan more (but cap at reasonable limit)
    if (!foundEmpty && rowCount === initialScan && initialScan < clearRows) {
        const additionalScan = Math.min(500, clearRows - initialScan);
        const additionalValues = sheet.getRange(dataStartRow + initialScan, actionIdDashboardCol, additionalScan, 1).getValues();
        for (let i = 0; i < additionalValues.length; i++) {
            const raw = additionalValues[i][0];
            const s = raw === null || raw === undefined ? '' : String(raw).trim();
            if (!s || /^no matching actions/i.test(s))
                break;
            if (/^[A-Z0-9-]+/.test(s)) {
                rowCount++;
            }
            else {
                break;
            }
        }
    }
    // Only format rows that have Action IDs
    if (rowCount > 0) {
        const editRange = sheet.getRange(dataStartRow, 1, rowCount, 1);
        editRange.clearDataValidations();
        editRange.insertCheckboxes();
        editRange.setValue(false);
        editRange.setBackground('#e3f2fd');
        editRange.setHorizontalAlignment('center');
    }
    // Ensure rows beyond data are cleared and reset to normal (batch operation)
    if (rowCount < clearRows) {
        const clearStartRow = dataStartRow + rowCount;
        const clearEndRow = dataStartRow + clearRows - 1;
        if (clearStartRow <= clearEndRow) {
            const clearRange = sheet.getRange(clearStartRow, 1, clearEndRow - clearStartRow + 1, tableHeaders.length + 1);
            clearRange.clearContent().clearFormat().clearDataValidations();
            clearRange
                .setBackground(null)
                .setFontWeight('normal')
                .setFontStyle('normal')
                .setFontColor(null)
                .setHorizontalAlignment('left');
        }
    }
    applyColumnWidthsFromActionTracker_(sheet, actionSheet, tableHeaders.length, 1);
    applyZoneDashboardTableColumnFormatting_(sheet, tableHeaders, headerRow, dataStartRow, clearRows);
    sheet.setFrozenRows(headerRow);
    // Lock down the dashboard: allow only Plant dropdown and Edit checkbox column
    protectZoneDashboardSheet_(sheet);
}
function isZoneDashboardSheet_(sheetName) {
    return ZONE_DASHBOARD_SHEETS.some(z => z.sheetName === sheetName);
}
function getZoneForDashboardSheet_(sheetName) {
    const match = ZONE_DASHBOARD_SHEETS.find(z => z.sheetName === sheetName);
    return match ? match.zone : null;
}
function handleZoneDashboardEditClick_(e) {
    if (!e || !e.range)
        return;
    const range = e.range;
    const sheet = range.getSheet();
    const sheetName = sheet.getName();
    if (!isZoneDashboardSheet_(sheetName))
        return;
    if (range.getColumn() !== 1)
        return;
    const row = range.getRow();
    const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
    if (row <= headerRow)
        return;
    const isChecked = e.value === true || e.value === 'TRUE';
    if (!isChecked)
        return;
    const actionId = String(getDashboardActionIdForRow_(sheet, row) || '').trim();
    try {
        range.setValue(false);
    }
    catch (resetErr) { }
    if (!actionId) {
        SpreadsheetApp.getActiveSpreadsheet().toast('No Action ID found on this row.', 'Edit', 4);
        return;
    }
    if (!isFeatureEnabled('FULL_ENTRY')) {
        SpreadsheetApp.getUi().alert('Feature Disabled', 'Full Entry is disabled. Enable FULL_ENTRY in feature flags to edit issues.', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    showFullEntryDialog({
        mode: 'edit',
        actionId: actionId,
        row: row,
        sheetName: sheetName
    });
}
function ensureZoneDashboardEditTrigger_() {
    const handler = 'handleZoneDashboardEditClick';
    const triggers = ScriptApp.getProjectTriggers();
    const exists = triggers.some(t => t.getHandlerFunction && t.getHandlerFunction() === handler);
    if (exists)
        return;
    ScriptApp.newTrigger(handler)
        .forSpreadsheet(getSpreadsheet())
        .onEdit()
        .create();
}
/**
 * Refresh dashboard table formatting when plant selection changes
 * Also updates plant dropdown to match Zone Tracker sheet
 * Only formats rows that have Action IDs, clears formatting for empty rows
 * Optimized for speed - minimal delays and efficient operations
 */
function refreshZoneDashboardTableFormatting_(sheet, zoneName) {
    try {
        // Cache the action sheet lookup (only do once) - use zone tracker as source
        const actionSheetName = resolveZoneTrackerSheetName_(zoneName);
        const actionSheet = getSheet(actionSheetName);
        if (!actionSheet)
            return;
        // Mirror tracker header width (avoid pulling in stray formatted columns).
        const rawLastCol = Math.max(1, actionSheet.getLastColumn());
        const lastRow = Math.max(2, actionSheet.getLastRow());
        const rawHeaders = actionSheet.getRange(1, 1, 1, rawLastCol).getValues()[0] || [];
        const headerColCount = Math.max(1, getLastNonEmptyHeaderCol_(rawHeaders));
        const actionHeaders = rawHeaders.slice(0, headerColCount);
        const lastCol = headerColCount;
        // Build header map once for efficient lookups (optimization)
        const headerMap = buildHeaderMap_(actionHeaders);
        // Find column indices using the pre-built map
        // Note: Fallback indices match new 52-column schema
        const actionIdCol = findColumnFromMap_(headerMap, ['action id', 'actionid'], fallbackSchemaCol_('ACTION_ID', 1));
        const plantCol = findColumnFromMap_(headerMap, ['plant'], fallbackSchemaCol_('PLANT', 4));
        const statusCol = findColumnFromMap_(headerMap, ['status'], fallbackSchemaCol_('STATUS', 17));
        const completionDateCol = findColumnFromMap_(headerMap, ['completion date', 'closed date', 'date closed'], fallbackSchemaCol_('COMPLETION_DATE', 19));
        const productionRiskCol = findColumnFromMap_(headerMap, ['production risk', 'safety risk'], fallbackSchemaCol_('PRODUCTION_RISK', 48));
        const productionImpactCol = findColumnFromMap_(headerMap, ['production impact'], fallbackSchemaCol_('PRODUCTION_IMPACT', 10));
        const roccSupportCol = findColumnFromMap_(headerMap, ['rocc support', 'rocc visibility', 'rocc escalation'], fallbackSchemaCol_('ROCC_SUPPORT', 37));
        const daysOpenCol = findColumnFromMap_(headerMap, ['days open', 'daysopen'], fallbackSchemaCol_('DAYS_OPEN', 29));
        const overdueCol = findColumnFromMap_(headerMap, ['overdue flag', 'overdue', 'is overdue'], fallbackSchemaCol_('OVERDUE_FLAG', 30));
        // Convert to column letters for formula building
        const lastColLetter = colToLetter_(lastCol);
        const plantColLetter = colToLetter_(plantCol);
        const statusColLetter = colToLetter_(statusCol);
        const completionDateColLetter = colToLetter_(completionDateCol);
        const productionRiskColLetter = colToLetter_(productionRiskCol);
        const productionImpactColLetter = colToLetter_(productionImpactCol);
        const roccSupportColLetter = colToLetter_(roccSupportCol);
        const daysOpenColLetter = colToLetter_(daysOpenCol);
        const overdueColLetter = colToLetter_(overdueCol);
        // Keep Plant dropdown in sync with zone tracker plants (All + zone plants)
        const plants = getZonePlantsForDashboard_(zoneName);
        const plantOptions = ['All'].concat(plants);
        const plantCell = sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1);
        const currentValue = String(plantCell.getValue() || '').trim();
        const isValidCurrent = !currentValue ||
            currentValue === 'All' ||
            plants.some(p => String(p).trim().toLowerCase() === currentValue.toLowerCase());
        if (!isValidCurrent) {
            plantCell.setValue('All');
        }
        else if (!currentValue) {
            plantCell.setValue('All');
        }
        try {
            const dv = SpreadsheetApp.newDataValidation()
                .requireValueInList(plantOptions, true)
                .setAllowInvalid(false)
                .setHelpText('Select a plant to filter this zone dashboard (or "All").')
                .build();
            plantCell.setDataValidation(dv);
        }
        catch (e) {
            // Non-fatal.
        }
        // Update hidden plant list for formulas (only if changed)
        writeZonePlantsList_(sheet, plants);
        const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
        const dataStartRow = headerRow + 1;
        const clearRows = Math.min(1000, Math.max(1, sheet.getMaxRows() - dataStartRow + 1));
        // Refresh KPI formulas for the selected plant
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.LAST_REFRESH_CELL_A1).setValue(new Date());
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OPEN_CELL_A1)
            .setFormula(buildOpenIssuesFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_OVERDUE_CELL_A1)
            .setFormula(buildOverdueItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), overdueColLetter, lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CRITICAL_CELL_A1)
            .setFormula(buildCriticalItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), productionRiskColLetter, productionImpactColLetter, lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_AVG_DAYS_OPEN_CELL_A1)
            .setFormula(buildAvgDaysOpenFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), daysOpenColLetter, lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSED_MTD_CELL_A1)
            .setFormula(buildClosedThisMonthFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_CLOSURE_RATE_CELL_A1)
            .setFormula(buildClosureRateFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), lastRow));
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.KPI_ROCC_CELL_A1)
            .setFormula(buildRoccItemsFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, plantColLetter, statusColLetter, completionDateColLetter, colToLetter_(actionIdCol), roccSupportColLetter, lastRow));
        // Always (re)apply the action table formula (B9) so older dashboard builds get upgraded
        // and we never keep a stale/circular formula around.
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.TABLE_START_CELL_A1).setFormula(buildFullActionTableFormula_(actionSheetName, ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1, lastColLetter, plantColLetter, lastRow));
        // IMPORTANT: do not clear/format the action table spill (columns B+) on plant changes.
        // Just reset/format the Edit checkbox column (A) based on the spilled results.
        const editColAll = sheet.getRange(dataStartRow, 1, clearRows, 1);
        editColAll.clearContent().clearDataValidations().clearFormat();
        editColAll
            .setBackground(null)
            .setFontWeight('normal')
            .setFontStyle('normal')
            .setFontColor(null)
            .setHorizontalAlignment('center')
            .setVerticalAlignment('middle');
        SpreadsheetApp.flush();
        // Optimized: Check if formula has calculated by reading a small sample first
        // This avoids waiting unnecessarily if data is already ready
        const actionIdDashboardCol = actionIdCol + 1;
        const testSample = sheet.getRange(dataStartRow, actionIdDashboardCol, Math.min(10, clearRows), 1).getValues();
        let hasData = false;
        // Quick check if any data exists
        for (let i = 0; i < testSample.length; i++) {
            const val = testSample[i][0];
            if (val && String(val).trim() && /^[A-Z0-9-]+/.test(String(val).trim())) {
                hasData = true;
                break;
            }
        }
        // Only wait if no data found (formula might still be calculating)
        if (!hasData) {
            Utilities.sleep(200); // Minimal wait only if needed
            SpreadsheetApp.flush();
        }
        // Detect rows with Action IDs (optimized scanning)
        // Start with smaller scan, expand if needed
        const initialScan = Math.min(500, clearRows);
        let idValues = sheet.getRange(dataStartRow, actionIdDashboardCol, initialScan, 1).getValues();
        let rowCount = 0;
        let foundEmpty = false;
        for (let i = 0; i < idValues.length; i++) {
            const raw = idValues[i][0];
            const s = raw === null || raw === undefined ? '' : String(raw).trim();
            if (!s) {
                foundEmpty = true;
                break;
            }
            if (/^no matching actions/i.test(s)) {
                foundEmpty = true;
                break;
            }
            // Only count rows with valid Action IDs
            if (/^[A-Z0-9-]+/.test(s)) {
                rowCount++;
            }
            else {
                foundEmpty = true;
                break;
            }
        }
        // If we hit the limit and didn't find empty, scan more (but cap at reasonable limit)
        if (!foundEmpty && rowCount === initialScan && initialScan < clearRows) {
            const additionalScan = Math.min(500, clearRows - initialScan);
            const additionalValues = sheet.getRange(dataStartRow + initialScan, actionIdDashboardCol, additionalScan, 1).getValues();
            for (let i = 0; i < additionalValues.length; i++) {
                const raw = additionalValues[i][0];
                const s = raw === null || raw === undefined ? '' : String(raw).trim();
                if (!s || /^no matching actions/i.test(s))
                    break;
                if (/^[A-Z0-9-]+/.test(s)) {
                    rowCount++;
                }
                else {
                    break;
                }
            }
        }
        // Format only rows with Action IDs (batch operation)
        if (rowCount > 0) {
            const editRange = sheet.getRange(dataStartRow, 1, rowCount, 1);
            // Batch all formatting operations
            editRange.clearDataValidations();
            editRange.insertCheckboxes();
            // Set all values at once instead of individually
            const checkboxValues = [];
            for (let i = 0; i < rowCount; i++) {
                checkboxValues.push([false]);
            }
            editRange.setValues(checkboxValues);
            editRange.setBackground('#e3f2fd');
            editRange.setHorizontalAlignment('center');
        }
        // Clear stale formatting below the current table (common after items are archived/deleted)
        // This does NOT touch values/formulas, only formats, so it won't break the spill.
        const tableWidth = actionHeaders.length + 1; // Edit col + tracker columns
        const remaining = clearRows - rowCount;
        if (remaining > 0) {
            const clearFormatRows = Math.min(300, remaining); // cap for performance
            const start = dataStartRow + rowCount;
            const formatRange = sheet.getRange(start, 1, clearFormatRows, tableWidth);
            formatRange.clearFormat();
        }
        // Update timestamp
        sheet.getRange(ZONE_DASHBOARD_LAYOUT.LAST_REFRESH_CELL_A1).setValue(new Date());
    }
    catch (err) {
        console.log('Error refreshing dashboard formatting:', err && err.message ? err.message : String(err));
    }
}
/**
 * Apply dashboard-friendly formatting to the zone action table:
 * - Column widths (overrides for key fields)
 * - Date/number formats (Target Date, Days Open, etc.)
 * - Header text clipping so labels don't visually run together
 */
function applyZoneDashboardTableColumnFormatting_(dashboardSheet, tableHeaders, headerRow, dataStartRow, clearRows) {
    try {
        if (!dashboardSheet || !Array.isArray(tableHeaders) || !tableHeaders.length)
            return;
        const tableWidth = tableHeaders.length + 1; // Edit col + tracker columns
        // Prevent header text from overflowing into blank header cells (avoids "Target Date production..." looking merged).
        try {
            dashboardSheet.getRange(headerRow, 1, 1, tableWidth)
                .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP)
                .setVerticalAlignment('middle');
        }
        catch (e) { }
        // Width overrides for the most common columns (case-insensitive match).
        const widthByHeader = {
            'action id': 170,
            'meeting id': 150,
            'date entered': 135,
            'date modified': 135,
            'entered by': 180,
            'plant': 140,
            'zone': 80,
            'system tag': 140,
            'category': 170,
            'sub-category': 150,
            'equipment type': 160,
            'issue description': 380,
            'immediate action': 320,
            'corrective action': 320,
            'responsible': 200,
            'status': 140,
            'priority': 120,
            'target date': 130,
            'completion date': 135,
            '% complete': 110,
            'days open': 110,
            'overdue flag': 120,
            'rocc support': 130,
            'support needed': 200,
            'rocc notes': 240,
            'wo number': 160,
            'wo status': 130,
            'wo follow-up date': 140,
            'moc sap#': 160,
            'moc status': 130,
            'moc follow-up date': 140,
            'root cause': 260,
            'lessons learned': 260,
            'notes': 260,
            'estimated cost': 120,
            'actual cost': 120,
            'cost benefit': 120,
            'production loss hours': 150,
            'production loss value': 150,
            'potential dollars': 150
        };
        // Apply width overrides for known columns, and shrink unlabeled trailing columns.
        for (let i = 0; i < tableHeaders.length; i++) {
            const raw = tableHeaders[i];
            const header = String(raw || '').trim();
            const key = header.toLowerCase();
            const dashboardCol = i + 2; // tracker columns start at B (col 2)
            if (!header) {
                // Keep blank-header columns narrow so they don't dominate the view.
                try {
                    dashboardSheet.setColumnWidth(dashboardCol, 80);
                }
                catch (e) { }
                continue;
            }
            const w = widthByHeader[key];
            if (w) {
                try {
                    dashboardSheet.setColumnWidth(dashboardCol, w);
                }
                catch (e) { }
            }
        }
        // Apply number formats across a bounded range (so FILTER spill displays cleanly).
        const endRow = dataStartRow + Math.max(1, clearRows) - 1;
        const dateRanges = [];
        const dateTimeRanges = [];
        const intRanges = [];
        const percentRanges = [];
        const currencyRanges = [];
        for (let i = 0; i < tableHeaders.length; i++) {
            const header = String(tableHeaders[i] || '').trim();
            if (!header)
                continue;
            const key = header.toLowerCase();
            const dashboardCol = i + 2;
            const colLetter = colToLetter_(dashboardCol);
            const a1 = `${colLetter}${dataStartRow}:${colLetter}${endRow}`;
            if (key === 'date entered' || key === 'date modified') {
                dateTimeRanges.push(a1);
                continue;
            }
            if (key.indexOf('date') >= 0) {
                dateRanges.push(a1);
            }
            if (key === 'days open') {
                intRanges.push(a1);
            }
            if (key === '% complete' || key.indexOf('%') >= 0 || key.indexOf('percent') >= 0) {
                percentRanges.push(a1);
            }
            if (key.indexOf('cost') >= 0 || key.indexOf('dollars') >= 0 || key.indexOf('production loss value') >= 0) {
                currencyRanges.push(a1);
            }
        }
        try {
            if (dateRanges.length)
                dashboardSheet.getRangeList(dateRanges).setNumberFormat('m/d/yyyy');
        }
        catch (e) { }
        try {
            if (dateTimeRanges.length)
                dashboardSheet.getRangeList(dateTimeRanges).setNumberFormat('m/d/yyyy h:mm');
        }
        catch (e) { }
        try {
            if (intRanges.length)
                dashboardSheet.getRangeList(intRanges).setNumberFormat('0');
        }
        catch (e) { }
        try {
            if (percentRanges.length)
                dashboardSheet.getRangeList(percentRanges).setNumberFormat('0%');
        }
        catch (e) { }
        try {
            if (currencyRanges.length)
                dashboardSheet.getRangeList(currencyRanges).setNumberFormat('$#,##0.00');
        }
        catch (e) { }
    }
    catch (err) {
        console.log('applyZoneDashboardTableColumnFormatting_ error:', err && err.message ? err.message : String(err));
    }
}
/**
 * Protect the dashboard sheet so users can only change filters + click edit checkboxes.
 * - Unprotected: Plant dropdown (B2) and Edit checkbox column (A9:A)
 * - Everything else: protected
 */
function protectZoneDashboardSheet_(sheet) {
    try {
        if (!sheet)
            return;
        // Remove prior protections we created (to keep this idempotent)
        const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
        existing.forEach(p => {
            const desc = String(p.getDescription() || '');
            if (desc.indexOf('ASU Zone Dashboard Lock') === 0) {
                try {
                    p.remove();
                }
                catch (e) { }
            }
        });
        const protection = sheet.protect();
        protection.setDescription('ASU Zone Dashboard Lock');
        protection.setWarningOnly(false);
        // Only the script owner/runner should be able to modify protected structure
        try {
            if (protection.canDomainEdit && protection.canDomainEdit()) {
                protection.setDomainEdit(false);
            }
        }
        catch (e) { }
        const plantCell = sheet.getRange(ZONE_DASHBOARD_LAYOUT.PLANT_CELL_A1);
        const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
        const dataStartRow = headerRow + 1;
        const editCol = sheet.getRange(dataStartRow, 1, sheet.getMaxRows() - dataStartRow + 1, 1);
        protection.setUnprotectedRanges([plantCell, editCol]);
        // Ensure the current executor remains an editor of the protection (so maintenance scripts/menu actions work)
        const email = (Session.getEffectiveUser && Session.getEffectiveUser()) ? Session.getEffectiveUser().getEmail() : '';
        if (email) {
            try {
                protection.addEditor(email);
            }
            catch (e) { }
        }
    }
    catch (err) {
        console.log('protectZoneDashboardSheet_ error:', err && err.message ? err.message : String(err));
    }
}
function getDashboardActionIdForRow_(sheet, row) {
    const defaultCol = 2; // Column B is Action ID in dashboard tables.
    const value = sheet.getRange(row, defaultCol).getValue();
    if (value !== null && value !== undefined && String(value).trim() !== '') {
        return value;
    }
    const headerRow = ZONE_DASHBOARD_LAYOUT.TABLE_HEADER_ROW;
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0] || [];
    let actionIdCol = 0;
    for (let c = 0; c < headers.length; c++) {
        const h = String(headers[c] || '').trim().toLowerCase();
        if (h === 'action id' || h === 'actionid') {
            actionIdCol = c + 1;
            break;
        }
    }
    if (!actionIdCol)
        actionIdCol = defaultCol;
    return sheet.getRange(row, actionIdCol).getValue();
}
function quoteSheet_(sheetName) {
    return "'" + String(sheetName).replace(/'/g, "''") + "'";
}
function resolveActionTrackerSheetName_() {
    const ss = getSpreadsheet();
    const preferred = CONFIG.SHEET_NAMES.ACTION_TRACKER;
    const fallbacks = ['Action Tracker'];
    const preferredSheet = ss.getSheetByName(preferred);
    if (preferredSheet)
        return preferred;
    for (const name of fallbacks) {
        const sheet = ss.getSheetByName(name);
        if (sheet)
            return name;
    }
    throw new Error('Action Tracker sheet not found. Checked: ' + [preferred, ...fallbacks].join(', '));
}
/**
 * Resolve the zone tracker sheet name for a given zone
 * @param {string} zoneName
 * @return {string}
 */
function resolveZoneTrackerSheetName_(zoneName) {
    const ss = getSpreadsheet();
    const zone = String(zoneName || '').trim();
    const configName = CONFIG.ZONE_SHEETS && CONFIG.ZONE_SHEETS[zone.toUpperCase()] ? CONFIG.ZONE_SHEETS[zone.toUpperCase()] : null;
    const fallbacks = [
        zone ? `${zone} Zone Tracker` : null
    ].filter(Boolean);
    const candidates = configName ? [configName, ...fallbacks] : fallbacks;
    for (const name of candidates) {
        const sheet = ss.getSheetByName(name);
        if (sheet)
            return name;
    }
    throw new Error('Zone Tracker sheet not found for zone: ' + zoneName);
}
function getActivePlantsForZone_(zoneName) {
    const zone = String(zoneName || '').trim();
    if (typeof CONFIG !== 'undefined' && CONFIG.PLANTS) {
        const plantsCfg = Object.values(CONFIG.PLANTS)
            .filter((p) => p && (p.active !== false) && p.zone === zone)
            .map((p) => p.name);
        const uniqueCfg = Array.from(new Set(plantsCfg)).sort();
        return uniqueCfg;
    }
    const plants = getActivePlantNames()
        .filter(p => (typeof getZoneForPlant === 'function') && getZoneForPlant(p) === zone);
    const uniquePlants = Array.from(new Set(plants));
    uniquePlants.sort();
    return uniquePlants;
}
function writeZonePlantsList_(dashboardSheet, plants) {
    const start = dashboardSheet.getRange(ZONE_DASHBOARD_LAYOUT.ZONE_PLANTS_START_CELL_A1);
    const startRow = start.getRow();
    const col = start.getColumn();
    // Only clear and write actual number of plants + buffer, not full 200 rows
    const clearRows = Math.min(200, (plants && plants.length ? plants.length + 10 : 10));
    dashboardSheet.getRange(startRow, col, clearRows, 1).clearContent();
    if (plants && plants.length) {
        const values = plants.map(p => [p]);
        dashboardSheet.getRange(startRow, col, values.length, 1).setValues(values);
    }
    dashboardSheet.hideColumn(dashboardSheet.getRange(startRow, col));
}
function getZonePlantsRangeA1_(dashboardSheet) {
    const start = dashboardSheet.getRange(ZONE_DASHBOARD_LAYOUT.ZONE_PLANTS_START_CELL_A1);
    const startRow = start.getRow();
    const colA1 = start.getA1Notation().replace(/[0-9]+$/, '');
    return '$' + colA1 + '$' + startRow + ':$' + colA1 + '$' + (startRow + 199);
}
function applyColumnWidthsFromActionTracker_(dashboardSheet, actionSheet, colCount, dashboardColOffset = 0) {
    if (!actionSheet)
        return;
    // Batch column width reads to reduce API calls
    try {
        const widths = [];
        for (let col = 1; col <= colCount; col++) {
            try {
                const w = actionSheet.getColumnWidth(col);
                widths.push(w && w > 0 ? w : 100); // Default to 100 if invalid
            }
            catch (e) {
                widths.push(100);
            }
        }
        // Apply widths in batch (unfortunately setColumnWidth doesn't support batch, but we can optimize loop)
        for (let i = 0; i < widths.length; i++) {
            dashboardSheet.setColumnWidth(i + 1 + dashboardColOffset, widths[i]);
        }
    }
    catch (e) {
        // Fallback to original method if batch fails
        for (let col = 1; col <= colCount; col++) {
            try {
                const w = actionSheet.getColumnWidth(col);
                if (w && w > 0) {
                    dashboardSheet.setColumnWidth(col + dashboardColOffset, w);
                }
            }
            catch (err) { }
        }
    }
}
function buildOpenIssuesFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    // Treat anything not Closed/Cancelled AND without a Completion Date as "open/active"
    const isActive = '(' + statusRange + '<>"Closed")*(' + statusRange + '<>"Cancelled")*(LEN(' + completionDateRange + ')=0)';
    return '=IFERROR(SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + '),0)';
}
function buildOverdueItemsFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, overdueColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const overdueRange = s + '!' + overdueColLetter + '2:' + overdueColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const isActive = '(' + statusRange + '<>"Closed")*(' + statusRange + '<>"Cancelled")*(LEN(' + completionDateRange + ')=0)';
    // Use pre-calculated Overdue Flag column instead of comparing Target Date < TODAY()
    const isOverdue = '(' + overdueRange + '="Yes")';
    return '=IFERROR(SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + '*' + isOverdue + '),0)';
}
function buildCriticalItemsFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, productionRiskColLetter, productionImpactColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const riskRange = s + '!' + productionRiskColLetter + '2:' + productionRiskColLetter + endRow;
    const impactRange = s + '!' + productionImpactColLetter + '2:' + productionImpactColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const isActive = '(' + statusRange + '<>"Closed")*(' + statusRange + '<>"Cancelled")*(LEN(' + completionDateRange + ')=0)';
    const isCritical = '((' + riskRange + '="Critical")+(' + impactRange + '="Critical")>0)';
    return '=IFERROR(SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + '*' + isCritical + '),0)';
}
function buildAvgDaysOpenFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, daysOpenColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    // Use pre-calculated Days Open column instead of calculating TODAY() - Meeting Date
    const daysOpenRange = s + '!' + daysOpenColLetter + '2:' + daysOpenColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const isActive = '(' + statusRange + '<>"Closed")*(' + statusRange + '<>"Cancelled")*(LEN(' + completionDateRange + ')=0)';
    const numerator = 'SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + '*' + daysOpenRange + ')';
    const denominator = 'SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + ')';
    return '=IFERROR(IF(' + denominator + '>0,' + numerator + '/' + denominator + ',0),0)';
}
function buildClosedThisMonthFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow;
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const isClosed = '((' + statusRange + '="Closed")+(LEN(' + completionDateRange + ')>0)>0)';
    const thisMonth = '(IFERROR((YEAR(' + completionDateRange + ')=YEAR(TODAY()))*(MONTH(' + completionDateRange + ')=MONTH(TODAY())),0))';
    return '=IFERROR(SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isClosed + '*' + thisMonth + '),0)';
}
function buildClosureRateFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(' + actionIdRange + '<>"")';
    const notCancelled = '(' + statusRange + '<>"Cancelled")';
    const isClosed = '((' + statusRange + '="Closed")+(LEN(' + completionDateRange + ')>0)>0)';
    const total = 'SUMPRODUCT(' + scope + '*' + hasActionId + '*' + notCancelled + ')';
    const closed = 'SUMPRODUCT(' + scope + '*' + hasActionId + '*' + notCancelled + '*' + isClosed + ')';
    return '=IFERROR(IF(' + total + '>0,' + closed + '/' + total + ',0),0)';
}
function buildRoccItemsFormula_(actionSheetName, plantCellA1, plantColLetter, statusColLetter, completionDateColLetter, actionIdColLetter, roccSupportColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const statusRange = s + '!' + statusColLetter + '2:' + statusColLetter + endRow;
    const completionDateRange = completionDateColLetter ? (s + '!' + completionDateColLetter + '2:' + completionDateColLetter + endRow) : '""';
    const actionIdRange = s + '!' + actionIdColLetter + '2:' + actionIdColLetter + endRow;
    const roccRange = s + '!' + roccSupportColLetter + '2:' + roccSupportColLetter + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const isActive = '(' + statusRange + '<>"Closed")*(' + statusRange + '<>"Cancelled")*(LEN(' + completionDateRange + ')=0)';
    const hasRocc = '(' + roccRange + '="Yes")';
    return '=IFERROR(SUMPRODUCT(' + scope + '*' + hasActionId + '*' + isActive + '*' + hasRocc + '),0)';
}
/**
 * Build the FILTER formula for the zone dashboard action table.
 *
 * @param {string} actionSheetName - Zone tracker sheet name
 * @param {string} plantCellA1 - Plant dropdown cell (e.g., 'B2')
 * @param {string} lastColLetter - Last column letter
 * @param {string} plantColLetter - Plant column letter
 * @param {number} lastRow - Last row in tracker
 * @return {string} Formula string
 */
function buildFullActionTableFormula_(actionSheetName, plantCellA1, lastColLetter, plantColLetter, lastRow) {
    const s = quoteSheet_(actionSheetName);
    const endRow = Math.max(2, lastRow || 2);
    const plantCell = '$' + plantCellA1.replace(/[0-9]+$/, '') + '$' + plantCellA1.match(/[0-9]+$/)[0];
    const plantRange = 'TRIM(' + s + '!' + plantColLetter + '2:' + plantColLetter + endRow + ')';
    const actionIdRange = s + '!A2:A' + endRow;
    const plantMatch = '(' + plantRange + '=TRIM(' + plantCell + '))';
    // IMPORTANT: For a zone dashboard, "All" should mean "all rows in this zone tracker".
    // Do NOT depend on the dashboard's hidden AZ plant list, or you can create circular refs if the table spills wide.
    const allRows = '(' + plantRange + '=' + plantRange + ')';
    const scope = 'IF(OR(TRIM(' + plantCell + ')="All",LEN(TRIM(' + plantCell + '))=0),' + allRows + ',' + plantMatch + ')';
    // Show any row with an Action ID; avoid hiding data due to status mismatches
    const hasActionId = '(LEN(' + actionIdRange + ')>0)';
    const filter = scope + '*' + hasActionId;
    const dataRange = s + '!A2:' + lastColLetter + endRow;
    return '=IFERROR(FILTER(' + dataRange + ',' + filter + '),IFERROR(QUERY(' + dataRange + ',"SELECT * WHERE 1=0"),"no matching actions"))';
}
function findHeaderColumn_(headers, possibleNames, fallback) {
    if (!headers || !Array.isArray(headers))
        return fallback;
    const lowerHeaders = headers.map(h => String(h || '').trim().toLowerCase());
    for (let i = 0; i < lowerHeaders.length; i++) {
        const h = lowerHeaders[i];
        for (let j = 0; j < possibleNames.length; j++) {
            if (h === String(possibleNames[j]).trim().toLowerCase()) {
                return i + 1;
            }
        }
    }
    return fallback;
}
/**
 * Build a header lookup map for efficient column finding.
 * Returns an object mapping lowercase header names to 1-based column indices.
 * @param {Array} headers - Array of header values
 * @return {Object} Map of lowercase header name to column index (1-based)
 */
function buildHeaderMap_(headers) {
    const map = {};
    if (!headers || !Array.isArray(headers)) return map;
    for (let i = 0; i < headers.length; i++) {
        const h = String(headers[i] || '').trim().toLowerCase();
        if (h && !map[h]) { // Only store first occurrence
            map[h] = i + 1;
        }
    }
    return map;
}
/**
 * Find column index using pre-built header map.
 * @param {Object} headerMap - Map from buildHeaderMap_
 * @param {Array} possibleNames - Array of possible header names to match
 * @param {number} fallback - Default column index if not found
 * @return {number} Column index (1-based)
 */
function findColumnFromMap_(headerMap, possibleNames, fallback) {
    if (!headerMap || !possibleNames) return fallback;
    for (let j = 0; j < possibleNames.length; j++) {
        const key = String(possibleNames[j]).trim().toLowerCase();
        if (headerMap[key]) {
            return headerMap[key];
        }
    }
    return fallback;
}
/**
 * Find last non-empty header column (1-based index)
 * Prevents dashboards from using huge ranges due to formatting-only columns.
 * @param {Array} headers
 * @return {number}
 */
function getLastNonEmptyHeaderCol_(headers) {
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
/**
 * Find last relevant column (1-based) based on either header content OR first data row content.
 * Helps dashboards include all tracker columns even when some headers are blank but data exists.
 * @param {Array} headers
 * @param {Array} sampleRow
 * @return {number}
 */
function getLastRelevantCol_(headers, sampleRow) {
    const h = Array.isArray(headers) ? headers : [];
    const r = Array.isArray(sampleRow) ? sampleRow : [];
    const n = Math.max(h.length, r.length);
    for (let i = n - 1; i >= 0; i--) {
        const hv = i < h.length ? h[i] : '';
        const rv = i < r.length ? r[i] : '';
        if ((hv !== null && hv !== undefined && String(hv).trim() !== '') ||
            (rv !== null && rv !== undefined && String(rv).trim() !== '')) {
            return i + 1;
        }
    }
    return 1;
}
function colToLetter_(colNum) {
    if (colNum < 1)
        return 'A';
    let letter = '';
    let num = colNum;
    while (num > 0) {
        const remainder = (num - 1) % 26;
        letter = String.fromCharCode(65 + remainder) + letter;
        num = Math.floor((num - 1) / 26);
    }
    return letter;
}
function fallbackSchemaCol_(fieldName, defaultCol) {
    if (typeof SCHEMA !== 'undefined' && SCHEMA.ACTION_TRACKER && SCHEMA.ACTION_TRACKER[fieldName] !== undefined) {
        return SCHEMA.ACTION_TRACKER[fieldName] + 1;
    }
    return defaultCol;
}
function getZonePlantsForDashboard_(zoneName) {
    // First try to get plants from the actual Zone Tracker sheet
    try {
        const zoneTrackerSheetName = CONFIG.ZONE_SHEETS && CONFIG.ZONE_SHEETS[zoneName.toUpperCase()]
            ? CONFIG.ZONE_SHEETS[zoneName.toUpperCase()]
            : zoneName + ' Zone Tracker';
        const ss = getSpreadsheet();
        const zoneTrackerSheet = ss.getSheetByName(zoneTrackerSheetName);
        if (zoneTrackerSheet) {
            const lastRow = zoneTrackerSheet.getLastRow();
            if (lastRow >= 2) {
                // Find Plant column in Zone Tracker (cache headers)
                const lastCol = zoneTrackerSheet.getLastColumn();
                const headers = zoneTrackerSheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
                const plantCol = findHeaderColumn_(headers, ['Plant', 'Plant Name'], fallbackSchemaCol_('PLANT', 4));
                if (plantCol > 0) {
                    // Optimize: Only read actual data rows, not entire column
                    const dataRowCount = lastRow - 1; // Exclude header
                    const plantValues = zoneTrackerSheet.getRange(2, plantCol, dataRowCount, 1).getValues();
                    const uniquePlants = [];
                    const seen = new Set();
                    // Process in single pass
                    for (let i = 0; i < plantValues.length; i++) {
                        const plant = String(plantValues[i][0] || '').trim();
                        if (plant && plant !== '' && !seen.has(plant.toLowerCase())) {
                            seen.add(plant.toLowerCase());
                            uniquePlants.push(plant);
                        }
                    }
                    if (uniquePlants.length > 0) {
                        uniquePlants.sort();
                        return uniquePlants;
                    }
                }
            }
        }
    }
    catch (err) {
        console.log('Error reading plants from Zone Tracker sheet:', err && err.message ? err.message : String(err));
    }
    // Fallback to CONFIG if Zone Tracker doesn't exist or has no data
    return getActivePlantsForZone_(zoneName);
}

