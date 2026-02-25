/**
 * ============================================================================
 * SETUPMASTERWORKBOOK.GS - Setup Current Workbook as Sequence Master
 * ============================================================================
 *
 * Run this function once to configure the current workbook as the master
 * for shared sequence management across multiple workbooks.
 *
 * This will:
 * 1. Get the current workbook's Spreadsheet ID
 * 2. Update Config.gs with the master workbook ID
 * 3. Initialize the Sequence Storage sheet
 * 4. Sync any existing local sequences to the master
 *
 * ============================================================================
 */
/**
 * Setup current workbook as master for shared sequences
 */
function setupCurrentWorkbookAsMaster() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const spreadsheetId = ss.getId();
    // Confirm with user
    const response = ui.alert('Setup Master Workbook', 'This will configure this workbook as the master for shared Action ID sequences.\n\n' +
        'Spreadsheet ID: ' + spreadsheetId + '\n\n' +
        'This workbook will store sequence counters that will be shared with other workbooks.\n\n' +
        'Continue?', ui.ButtonSet.YES_NO);
    if (response !== ui.Button.YES) {
        return;
    }
    try {
        // Step 1: Set the master workbook ID in System Settings sheet
        const settingsSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SYSTEM_SETTINGS);
        if (settingsSheet) {
            // Check if setting already exists
            const data = settingsSheet.getDataRange().getValues();
            let found = false;
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === 'SHARED_SEQUENCE_WORKBOOK_ID') {
                    settingsSheet.getRange(i + 1, 2).setValue(spreadsheetId);
                    found = true;
                    break;
                }
            }
            if (!found) {
                // Add new row
                const lastRow = settingsSheet.getLastRow();
                settingsSheet.getRange(lastRow + 1, 1, 1, 2).setValues([['SHARED_SEQUENCE_WORKBOOK_ID', spreadsheetId]]);
            }
        }
        // Protect System Settings so only Manager/Admin can edit it
        protectSystemSettingsSheetManagerAdmin_(ss);
        // Step 2: Initialize sequence storage sheet
        const sequenceSheet = getSequenceStorageSheetForSetup_(ss);
        if (sequenceSheet) {
            logMessage('INFO', 'Sequence Storage sheet ready');
        }
        // Step 2b: Protect master sequence storage (Manager/Admin only)
        if (sequenceSheet) {
            protectSequenceStorageSheetManagerAdmin_(ss, sequenceSheet);
        }
        // Step 3: Sync local sequences to master
        const props = PropertiesService.getScriptProperties();
        const keys = props.getKeys();
        let synced = 0;
        if (sequenceSheet) {
            keys.forEach(key => {
                if (key.startsWith('ACTION_SEQ_')) {
                    const value = parseInt(props.getProperty(key) || '0', 10);
                    // Read from master sheet
                    const data = sequenceSheet.getDataRange().getValues();
                    let masterValue = 0;
                    let foundRow = -1;
                    for (let i = 1; i < data.length; i++) {
                        if (data[i][0] === key) {
                            masterValue = parseInt(data[i][1] || '0', 10);
                            foundRow = i + 1;
                            break;
                        }
                    }
                    // Use the higher value to avoid duplicates
                    const finalValue = Math.max(value, masterValue);
                    if (finalValue > masterValue) {
                        if (foundRow > 0) {
                            // Update existing row
                            sequenceSheet.getRange(foundRow, 2).setValue(finalValue);
                            sequenceSheet.getRange(foundRow, 3).setValue(new Date());
                        }
                        else {
                            // Add new row
                            const lastRow = sequenceSheet.getLastRow();
                            sequenceSheet.getRange(lastRow + 1, 1, 1, 3).setValues([[key, finalValue, new Date()]]);
                        }
                        synced++;
                    }
                    else if (finalValue > 0 && masterValue === 0) {
                        // Initialize if master is empty
                        const lastRow = sequenceSheet.getLastRow();
                        sequenceSheet.getRange(lastRow + 1, 1, 1, 3).setValues([[key, finalValue, new Date()]]);
                        synced++;
                    }
                }
            });
            SpreadsheetApp.flush();
        }
        // Step 4: Show success message with instructions
        const message = '✅ Master Workbook Setup Complete!\n\n' +
            'Spreadsheet ID: ' + spreadsheetId + '\n\n' +
            'Synced ' + synced + ' sequence(s) to master storage.\n\n' +
            'Next Steps:\n' +
            '1. Copy this Spreadsheet ID: ' + spreadsheetId + '\n' +
            '2. In your other 2 workbooks, update Config.gs:\n' +
            '   SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID = "' + spreadsheetId + '"\n' +
            '3. Or add to System Settings sheet:\n' +
            '   SHARED_SEQUENCE_WORKBOOK_ID = ' + spreadsheetId + '\n' +
            '4. Push changes to those workbooks\n\n' +
            'This workbook is now the master for shared sequences.';
        ui.alert('Master Workbook Configured', message, ui.ButtonSet.OK);
        // Also log the ID for easy copying
        Logger.log('Master Workbook ID: ' + spreadsheetId);
        Logger.log('Copy this ID to configure other workbooks');
    }
    catch (e) {
        ui.alert('Error', 'Failed to setup master workbook: ' + e.message, ui.ButtonSet.OK);
        logMessage('ERROR', 'Setup master workbook failed: ' + e.message);
    }
}
/**
 * Get or create Sequence Storage sheet in current workbook
 */
function getSequenceStorageSheetForSetup_(workbook) {
    if (!workbook)
        workbook = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = 'Sequence Storage';
    let sheet = workbook.getSheetByName(sheetName);
    if (!sheet) {
        // Create the sheet with headers
        sheet = workbook.insertSheet(sheetName);
        sheet.getRange(1, 1, 1, 3).setValues([['Key', 'Value', 'Last Updated']]);
        sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
        sheet.setFrozenRows(1);
        // Format header row
        sheet.getRange(1, 1, 1, 3)
            .setBackground('#006272')
            .setFontColor('#ffffff')
            .setHorizontalAlignment('center');
        // Set column widths
        sheet.setColumnWidth(1, 200);
        sheet.setColumnWidth(2, 100);
        sheet.setColumnWidth(3, 180);
        // Format date column
        sheet.getRange(2, 3, 1000, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
        logMessage('INFO', 'Created Sequence Storage sheet');
    }
    return sheet;
}
/**
 * Display current master workbook configuration
 */
function showMasterWorkbookConfig() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const currentId = ss.getId();
    // Check System Settings first, then Config
    let masterId = null;
    try {
        if (typeof getSystemSetting === 'function') {
            masterId = getSystemSetting('SHARED_SEQUENCE_WORKBOOK_ID');
        }
    }
    catch (e) {
        // Ignore
    }
    if (!masterId && typeof CONFIG !== 'undefined' && CONFIG.SYSTEM && CONFIG.SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID) {
        masterId = CONFIG.SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID;
    }
    const isMaster = (masterId === currentId || masterId === null);
    let message = 'Current Workbook ID: ' + currentId + '\n\n';
    if (isMaster) {
        message += '✅ This workbook IS configured as the master.\n\n';
        message += 'Sequence Storage: ';
        const storageSheet = ss.getSheetByName('Sequence Storage');
        if (storageSheet) {
            const rowCount = Math.max(0, storageSheet.getLastRow() - 1);
            message += 'Ready (' + rowCount + ' sequences stored)\n\n';
        }
        else {
            message += 'Not initialized (run "Setup as Master Workbook" from menu)\n\n';
        }
    }
    else {
        message += 'Master Workbook ID: ' + masterId + '\n';
        message += 'This workbook uses shared sequences from the master.\n\n';
    }
    message += 'To configure other workbooks:\n';
    message += '1. Copy this ID: ' + currentId + '\n';
    message += '2. In their Config.gs, set:\n';
    message += '   SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID = "' + currentId + '"\n';
    message += '3. Or add to System Settings sheet:\n';
    message += '   SHARED_SEQUENCE_WORKBOOK_ID = ' + currentId;
    ui.alert('Master Workbook Configuration', message, ui.ButtonSet.OK);
}
/**
 * Protect the Sequence Storage sheet so only manager/admin allowlists can edit it.
 * Uses System Settings keys: adminEmails, managerEmails.
 */
function protectSequenceStorageSheetManagerAdmin_(workbook, sheet) {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ss = workbook || SpreadsheetApp.getActiveSpreadsheet();
    const target = sheet || ss.getSheetByName('Sequence Storage');
    if (!target)
        return;
    const adminEmailsRaw = (typeof getSystemSetting === 'function') ? (getSystemSetting('adminEmails') || '') : '';
    const managerEmailsRaw = (typeof getSystemSetting === 'function') ? (getSystemSetting('managerEmails') || '') : '';
    const currentEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
    const allowed = []
        .concat(adminEmailsRaw ? adminEmailsRaw.split(',') : [])
        .concat(managerEmailsRaw ? managerEmailsRaw.split(',') : [])
        .concat(currentEmail ? [currentEmail] : [])
        .map(e => String(e || '').trim())
        .filter(Boolean);
    const protection = target.protect().setDescription('Master sequence storage (Manager/Admin only)');
    try {
        protection.setWarningOnly(false);
    }
    catch (e) { }
    try {
        const existingEditors = protection.getEditors();
        if (existingEditors && existingEditors.length)
            protection.removeEditors(existingEditors);
    }
    catch (e) { }
    if (allowed.length) {
        try {
            protection.addEditors(allowed);
        }
        catch (e) { }
    }
    try {
        protection.setDomainEdit(false);
    }
    catch (e) { }
}
/**
 * Protect the System Settings sheet so only manager/admin allowlists can edit it.
 * Uses System Settings keys: adminEmails, managerEmails.
 */
function protectSystemSettingsSheetManagerAdmin_(workbook) {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ss = workbook || SpreadsheetApp.getActiveSpreadsheet();
    const target = ss.getSheetByName((typeof CONFIG !== 'undefined' && CONFIG.SHEET_NAMES && CONFIG.SHEET_NAMES.SYSTEM_SETTINGS)
        ? CONFIG.SHEET_NAMES.SYSTEM_SETTINGS
        : 'System Settings');
    if (!target)
        return;
    const adminEmailsRaw = (typeof getSystemSetting === 'function') ? (getSystemSetting('adminEmails') || '') : '';
    const managerEmailsRaw = (typeof getSystemSetting === 'function') ? (getSystemSetting('managerEmails') || '') : '';
    const currentEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
    const allowed = []
        .concat(adminEmailsRaw ? adminEmailsRaw.split(',') : [])
        .concat(managerEmailsRaw ? managerEmailsRaw.split(',') : [])
        .concat(currentEmail ? [currentEmail] : [])
        .map(e => String(e || '').trim())
        .filter(Boolean);
    const protection = target.protect().setDescription('System Settings (Manager/Admin only)');
    try {
        protection.setWarningOnly(false);
    }
    catch (e) { }
    try {
        const existingEditors = protection.getEditors();
        if (existingEditors && existingEditors.length)
            protection.removeEditors(existingEditors);
    }
    catch (e) { }
    if (allowed.length) {
        try {
            protection.addEditors(allowed);
        }
        catch (e) { }
    }
    try {
        protection.setDomainEdit(false);
    }
    catch (e) { }
}
/**
 * Menu entry point: protect System Settings
 */
function protectSystemSettingsSheet() {
    protectSystemSettingsSheetManagerAdmin_(SpreadsheetApp.getActiveSpreadsheet());
    SpreadsheetApp.getUi().alert('✅ Protected System Settings (Manager/Admin only).');
}
/**
 * ============================================================================
 * IMPORTSEQUENCES.GS - Import Sequences from External Workbooks
 * ============================================================================
 * * Scans external workbooks for Action IDs (Format: PLANT-TYPE-YYDDD-SEQ)
 * and populates the Master Sequence Storage with the highest numbers found.
 */

function runSequenceImport() {
  // 1. CONFIGURATION: List your external workbooks here
  const EXTERNAL_SOURCES = [
    { 
      id: '13Nhvb-Mhhw78c9NRJNMjvne2fahmXDhJvJCAFQdKGUY', 
      name: 'Rocc Workbook' 
    },
    { 
      id: '1sdfIEB8Ik4dEI2OtKIZEd55Wao841Rc2Keb43Xp-GPU', 
      name: 'Old Tracker' 
    }
  ];

  // 2. SETUP: Get Master Storage Sheet
  const masterSS = SpreadsheetApp.getActiveSpreadsheet();
  let storageSheet = masterSS.getSheetByName('Sequence Storage');
  
  if (!storageSheet) {
    SpreadsheetApp.getUi().alert('Error: "Sequence Storage" sheet not found. Run "Setup Master Workbook" first.');
    return;
  }

  // 3. SCANNING PROCESS
  let updates = 0;
  const sequenceMap = new Map(); // Stores key -> max value

  // Load existing master data first so we don't overwrite with lower numbers
  const masterData = storageSheet.getDataRange().getValues();
  for (let i = 1; i < masterData.length; i++) {
    if (masterData[i][0]) {
      sequenceMap.set(masterData[i][0], parseInt(masterData[i][1] || 0, 10));
    }
  }

  // Loop through external workbooks
  EXTERNAL_SOURCES.forEach(source => {
    try {
      Logger.log(`Opening ${source.name}...`);
      const extSS = SpreadsheetApp.openById(source.id);
      const sheets = extSS.getSheets();

      // Loop through every sheet in the external workbook
      sheets.forEach(sheet => {
        // Skip obvious non-data sheets to save time
        const sheetName = sheet.getName();
        if (sheetName === 'Config' || sheetName === 'Lists' || sheetName === 'Instructions') return;

        // Get all data (assumes IDs are in the first 5 columns to be safe)
        const lastRow = sheet.getLastRow();
        if (lastRow < 2) return;
        
        // Grab the first 5 columns to scan for IDs
        const data = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
        
        // Regex to find IDs: PLANT-TYPEYYDDD-SEQ (e.g., ASU1-BW26014-05)
        // Group 1: Plant, Group 2: Type, Group 3: Date, Group 4: Seq
        const idRegex = /^([A-Z0-9]+)-([A-Z]+)(\d{5})-(\d+)$/i;

        for (let r = 0; r < data.length; r++) {
          for (let c = 0; c < data[r].length; c++) {
            const cellValue = String(data[r][c]).trim();
            const match = cellValue.match(idRegex);

            if (match) {
              const plant = match[1].toUpperCase();
              const type = match[2].toUpperCase();
              const date = match[3];
              const seqNum = parseInt(match[4], 10);

              // Construct the Key used in Sequence Storage
              // Key Format: ACTION_SEQ_PLANT_TYPEYYDDD
              const key = `ACTION_SEQ_${plant}_${type}${date}`;

              // Check if this is the highest number we've seen
              const currentMax = sequenceMap.get(key) || 0;
              if (seqNum > currentMax) {
                sequenceMap.set(key, seqNum);
                Logger.log(`Found higher seq for ${key}: ${seqNum} in ${source.name}`);
              }
            }
          }
        }
      });
    } catch (e) {
      Logger.log(`Error scanning ${source.name}: ${e.message}`);
      SpreadsheetApp.getUi().alert(`Could not open ${source.name}. Check permissions or ID.`);
    }
  });

  // 4. WRITE RESULTS TO MASTER
  // Convert Map to array for writing
  const output = [];
  sequenceMap.forEach((value, key) => {
    output.push([key, value, new Date()]);
  });

  if (output.length > 0) {
    // Clear old data (keep header)
    if (storageSheet.getLastRow() > 1) {
      storageSheet.getRange(2, 1, storageSheet.getLastRow() - 1, 3).clearContent();
    }
    // Write new data
    storageSheet.getRange(2, 1, output.length, 3).setValues(output);
    updates = output.length;
  }

  SpreadsheetApp.getUi().alert(`Import Complete!\n\nScanned: ${EXTERNAL_SOURCES.length} workbooks.\nUpdated: ${updates} sequence keys.`);
}