/**
 * ============================================================================
 * WOMANAGEMENT.GS - WORK ORDER TRACKER BACKEND MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Backend processing for the Work Order Tracker form:
 * - Work Order CRUD operations
 * - WO Tracker sheet management
 * - Linked action handling
 *
 * @version 2.0.0
 * @requires Config.gs, Schema.gs
 * ============================================================================
 */
// ============================================================================
// FORM DISPLAY
// ============================================================================
/**
 * Show the Work Order Tracker form
 */
function showWoForm() {
    const template = HtmlService.createTemplateFromFile('phase-2-enterprise/WoForm');
    // Performance: inject config so the form can render dropdowns immediately without an RPC.
    try {
        template.bootstrapConfig = getWoFormConfig();
    }
    catch (e) {
        template.bootstrapConfig = null;
    }
    const html = template.evaluate()
        .setWidth(1150)
        .setHeight(800);
    SpreadsheetApp.getUi().showModelessDialog(html, '🔧 Work Order Tracker - ASU');
}
/**
 * Get WO form configuration
 */
function getWoFormConfig() {
    return {
        plants: getActivePlantNames(),
        pilotPlant: CONFIG.DEPLOYMENT.PILOT_PLANT,
        currentUser: Session.getActiveUser().getEmail()
    };
}
// ============================================================================
// WORK ORDER CRUD OPERATIONS
// ============================================================================
/**
 * Get all Work Orders
 */
function getAllWorkOrders() {
    const key = 'wo:all';
    const compute = () => {
        try {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            let sheet = ss.getSheetByName('WO Tracker');
            if (!sheet) {
                return [];
            }
            const data = sheet.getDataRange().getValues();
            if (data.length <= 1)
                return [];
            const workOrders = [];
            for (let i = 1; i < data.length; i++) {
                const row = data[i];
                if (!row[0])
                    continue;
                workOrders.push({
                    woNumber: row[0],
                    plant: row[1],
                    zone: row[2],
                    woType: row[3],
                    priority: row[4],
                    description: row[5],
                    equipment: row[6],
                    system: row[7],
                    status: row[8],
                    assignedTo: row[9],
                    createdDate: formatDateForFormWo(row[10]),
                    requiredDate: formatDateForFormWo(row[11]),
                    scheduledStart: formatDateForFormWo(row[12]),
                    scheduledEnd: formatDateForFormWo(row[13]),
                    actualStart: formatDateForFormWo(row[14]),
                    actualEnd: formatDateForFormWo(row[15]),
                    estHours: row[16],
                    actHours: row[17],
                    estCost: row[18],
                    actCost: row[19],
                    partsRequired: row[20],
                    reqLoto: row[21] === 'Yes',
                    reqConfinedSpace: row[22] === 'Yes',
                    reqHotWork: row[23] === 'Yes',
                    reqElevated: row[24] === 'Yes',
                    reqOutage: row[25] === 'Yes',
                    reqContractor: row[26] === 'Yes',
                    linkedActions: row[27] ? row[27].split(',').map(s => s.trim()) : [],
                    relatedMoc: row[28],
                    workPerformed: row[29],
                    notes: row[30],
                    enteredDate: row[31],
                    enteredBy: row[32],
                    lastModified: row[33]
                });
            }
            return workOrders;
        }
        catch (error) {
            console.error('Error getting Work Orders:', error);
            return [];
        }
    };
    try {
        if (typeof getOrCache === 'function')
            return getOrCache(key, compute, 60) || [];
    }
    catch (e) { }
    return compute();
}
/**
 * Save Work Order (create or update)
 */
function saveWorkOrder(formData) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        let sheet = ss.getSheetByName('WO Tracker');
        // Create sheet if it doesn't exist
        if (!sheet) {
            sheet = createWoTrackerSheet(ss);
        }
        const zone = getZoneForPlant(formData.plant);
        const now = new Date();
        const user = Session.getActiveUser().getEmail();
        // Prepare row data
        const rowData = [
            formData.woNumber,
            formData.plant,
            zone,
            formData.woType,
            formData.priority,
            formData.description,
            formData.equipment,
            formData.system,
            formData.status,
            formData.assignedTo,
            formData.createdDate,
            formData.requiredDate,
            formData.scheduledStart,
            formData.scheduledEnd,
            formData.actualStart,
            formData.actualEnd,
            formData.estHours,
            formData.actHours,
            formData.estCost,
            formData.actCost,
            formData.partsRequired,
            formData.reqLoto ? 'Yes' : 'No',
            formData.reqConfinedSpace ? 'Yes' : 'No',
            formData.reqHotWork ? 'Yes' : 'No',
            formData.reqElevated ? 'Yes' : 'No',
            formData.reqOutage ? 'Yes' : 'No',
            formData.reqContractor ? 'Yes' : 'No',
            formData.linkedActions ? formData.linkedActions.join(', ') : '',
            formData.relatedMoc,
            formData.workPerformed,
            formData.notes,
            formData.isUpdate ? '' : now, // Entered date (only for new)
            formData.isUpdate ? '' : user, // Entered by (only for new)
            now // Last modified
        ];
        if (formData.isUpdate) {
            // Find and update existing row
            const data = sheet.getDataRange().getValues();
            let rowIndex = -1;
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === formData.woNumber) {
                    rowIndex = i + 1;
                    // Preserve entered date and entered by
                    rowData[31] = data[i][31];
                    rowData[32] = data[i][32];
                    break;
                }
            }
            if (rowIndex > 0) {
                sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
            }
            else {
                return { success: false, error: 'Work Order not found for update' };
            }
        }
        else {
            // Append new row
            sheet.appendRow(rowData);
        }
        logActivity('WO Saved', `WO ${formData.woNumber} saved for ${formData.plant}`);
        // Invalidate WO cache so list refreshes quickly on next load
        try {
            if (typeof clearCache === 'function')
                clearCache('wo:all');
        }
        catch (e) { }
        return {
            success: true,
            woNumber: formData.woNumber
        };
    }
    catch (error) {
        console.error('Error saving Work Order:', error);
        return { success: false, error: error.message };
    }
}
/**
 * Create WO Tracker sheet
 */
function createWoTrackerSheet(ss) {
    const sheet = ss.insertSheet('WO Tracker');
    const headers = [
        'WO Number',
        'Plant',
        'Zone',
        'WO Type',
        'Priority',
        'Description',
        'Equipment',
        'System',
        'Status',
        'Assigned To',
        'Created Date',
        'Required Date',
        'Scheduled Start',
        'Scheduled End',
        'Actual Start',
        'Actual End',
        'Est Hours',
        'Act Hours',
        'Est Cost',
        'Act Cost',
        'Parts Required',
        'LOTO',
        'Confined Space',
        'Hot Work',
        'Elevated Work',
        'Outage Req',
        'Contractor Req',
        'Linked Actions',
        'Related MOC',
        'Work Performed',
        'Notes',
        'Entered Date',
        'Entered By',
        'Last Modified'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#2980b9')
        .setFontColor('white')
        .setFontWeight('bold');
    sheet.setFrozenRows(1);
    // Set column widths
    sheet.setColumnWidth(1, 120); // WO Number
    sheet.setColumnWidth(2, 100); // Plant
    sheet.setColumnWidth(3, 80); // Zone
    sheet.setColumnWidth(4, 80); // WO Type
    sheet.setColumnWidth(5, 80); // Priority
    sheet.setColumnWidth(6, 250); // Description
    sheet.setColumnWidth(7, 120); // Equipment
    sheet.setColumnWidth(8, 100); // System
    sheet.setColumnWidth(9, 100); // Status
    return sheet;
}
/**
 * Get Work Order by number
 */
function getWoByNumber(woNumber) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('WO Tracker');
        if (!sheet)
            return null;
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === woNumber) {
                return {
                    woNumber: data[i][0],
                    plant: data[i][1],
                    description: data[i][5],
                    status: data[i][8]
                };
            }
        }
        return null;
    }
    catch (error) {
        console.error('Error getting WO:', error);
        return null;
    }
}
/**
 * Delete Work Order
 */
function deleteWorkOrder(woNumber) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('WO Tracker');
        if (!sheet)
            return { success: false, error: 'WO Tracker not found' };
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === woNumber) {
                sheet.deleteRow(i + 1);
                logActivity('WO Deleted', `WO ${woNumber} deleted`);
                try {
                    if (typeof clearCache === 'function')
                        clearCache('wo:all');
                }
                catch (e) { }
                return { success: true };
            }
        }
        return { success: false, error: 'Work Order not found' };
    }
    catch (error) {
        console.error('Error deleting WO:', error);
        return { success: false, error: error.message };
    }
}
/**
 * Get WO statistics
 */
function getWoStats(plant = null) {
    try {
        const workOrders = getAllWorkOrders();
        let filtered = workOrders;
        if (plant) {
            filtered = workOrders.filter(wo => wo.plant === plant);
        }
        return {
            total: filtered.length,
            open: filtered.filter(w => w.status === 'Open').length,
            planned: filtered.filter(w => w.status === 'Planned').length,
            inProgress: filtered.filter(w => w.status === 'In Progress').length,
            onHold: filtered.filter(w => w.status === 'On Hold').length,
            complete: filtered.filter(w => w.status === 'Complete').length,
            closed: filtered.filter(w => w.status === 'Closed').length,
            critical: filtered.filter(w => w.priority === 'Critical').length,
            high: filtered.filter(w => w.priority === 'High').length
        };
    }
    catch (error) {
        console.error('Error getting WO stats:', error);
        return { total: 0 };
    }
}
/**
 * Get overdue Work Orders
 */
function getOverdueWorkOrders() {
    try {
        const workOrders = getAllWorkOrders();
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        return workOrders.filter(function (wo) {
            if (wo.status === 'Complete' || wo.status === 'Closed')
                return false;
            if (!wo.requiredDate)
                return false;
            const required = new Date(wo.requiredDate);
            return required < today;
        });
    }
    catch (error) {
        console.error('Error getting overdue WOs:', error);
        return [];
    }
}
// ============================================================================
// HELPER FUNCTIONS
// ============================================================================
/**
 * Format date for form display
 * @param {Date|string} date - Date to format
 * @return {string} ISO date string (YYYY-MM-DD)
 */
function formatDateForFormWo(date) {
    if (!date)
        return '';
    try {
        const d = new Date(date);
        if (isNaN(d.getTime()))
            return '';
        return d.toISOString().split('T')[0];
    }
    catch (e) {
        return '';
    }
}
// ============================================================================
// MENU INTEGRATION
// ============================================================================
/**
 * Add WO menu item (call from MenuSystem.gs)
 */
function addWoMenuItem(menu) {
    menu.addItem('🔧 Work Order Tracker', 'showWoForm');
}
