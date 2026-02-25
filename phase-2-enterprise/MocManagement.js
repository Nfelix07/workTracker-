/**
 * ============================================================================
 * MOCMANAGEMENT.GS - MOC TRACKER BACKEND (SIMPLIFIED)
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 * ============================================================================
 */
/**
 * Show the MOC Tracker form
 */
function showMocForm() {
    const template = HtmlService.createTemplateFromFile('phase-2-enterprise/MocForm');
    // Performance: inject config so dropdowns can render without an extra RPC.
    try {
        template.bootstrapConfig = getMocFormConfig();
    }
    catch (e) {
        template.bootstrapConfig = null;
    }
    const html = template.evaluate()
        .setWidth(950)
        .setHeight(700);
    SpreadsheetApp.getUi().showModelessDialog(html, '📝 MOC Tracker - ASU');
}
/**
 * Get MOC form configuration
 */
function getMocFormConfig() {
    return {
        plants: getActivePlantNames(),
        pilotPlant: CONFIG.DEPLOYMENT.PILOT_PLANT,
        currentUser: Session.getActiveUser().getEmail()
    };
}
/**
 * Get all MOCs
 */
function getAllMocs() {
    const key = 'moc:all';
    const compute = () => {
        try {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            let sheet = ss.getSheetByName('MOC Tracker');
            if (!sheet)
                return [];
            const data = sheet.getDataRange().getValues();
            if (data.length <= 1)
                return [];
            const mocs = [];
            for (let i = 1; i < data.length; i++) {
                const row = data[i];
                if (!row[0])
                    continue;
                mocs.push({
                    mocNumber: row[0],
                    plant: row[1],
                    zone: row[2],
                    title: row[3],
                    description: row[4],
                    status: row[5],
                    assignedTo: row[6],
                    createdBy: row[7],
                    createdDate: formatDateForFormMoc(row[8]),
                    linkedActions: row[9] ? row[9].split(',').map(s => s.trim()) : [],
                    relatedMoc: row[10],
                    workPerformed: row[11],
                    notes: row[12],
                    lastModified: row[13]
                });
            }
            return mocs;
        }
        catch (error) {
            console.error('Error getting MOCs:', error);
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
 * Save MOC (create or update)
 */
function saveMoc(formData) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        let sheet = ss.getSheetByName('MOC Tracker');
        if (!sheet) {
            sheet = createMocTrackerSheet(ss);
        }
        const zone = getZoneForPlant(formData.plant);
        const now = new Date();
        const rowData = [
            formData.mocNumber,
            formData.plant,
            zone,
            formData.title,
            formData.description,
            formData.status,
            formData.assignedTo,
            formData.createdBy,
            formData.createdDate,
            formData.linkedActions ? formData.linkedActions.join(', ') : '',
            formData.relatedMoc,
            formData.workPerformed,
            formData.notes,
            now
        ];
        if (formData.isUpdate) {
            const data = sheet.getDataRange().getValues();
            let rowIndex = -1;
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === formData.mocNumber) {
                    rowIndex = i + 1;
                    rowData[7] = data[i][7]; // Preserve createdBy
                    rowData[8] = data[i][8]; // Preserve createdDate
                    break;
                }
            }
            if (rowIndex > 0) {
                sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
            }
            else {
                return { success: false, error: 'MOC not found for update' };
            }
        }
        else {
            sheet.appendRow(rowData);
        }
        logActivity('MOC Saved', 'MOC ' + formData.mocNumber + ' saved for ' + formData.plant);
        // Invalidate MOC cache so list refreshes quickly on next load
        try {
            if (typeof clearCache === 'function')
                clearCache('moc:all');
        }
        catch (e) { }
        return { success: true, mocNumber: formData.mocNumber };
    }
    catch (error) {
        console.error('Error saving MOC:', error);
        return { success: false, error: error.message };
    }
}
/**
 * Create MOC Tracker sheet
 */
function createMocTrackerSheet(ss) {
    const sheet = ss.insertSheet('MOC Tracker');
    const headers = [
        'MOC Number', 'Plant', 'Zone', 'Title', 'Description',
        'Status', 'Assigned To', 'Created By', 'Created Date',
        'Linked Actions', 'Related MOC', 'Work Performed', 'Notes', 'Last Modified'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#27ae60')
        .setFontColor('white')
        .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 80);
    sheet.setColumnWidth(4, 200);
    sheet.setColumnWidth(5, 250);
    return sheet;
}
/**
 * Format date for form display
 */
function formatDateForFormMoc(date) {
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
