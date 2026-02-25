/**
 * ============================================================================
 * SHAREDSEQUENCEMANAGER.GS - SHARED SEQUENCE MANAGEMENT FOR MULTIPLE WORKBOOKS
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Manages shared Action ID sequences across multiple workbooks using a
 * master workbook for centralized sequence storage.
 *
 * Features:
 * - Centralized sequence storage in master workbook
 * - Lock mechanism to prevent race conditions
 * - Automatic fallback to local storage if master unavailable
 * - Retry logic for transient failures
 *
 * @version 1.0.0
 * @requires Config.gs, IDGenerators.gs
 * ============================================================================
 */
// ============================================================================
// CONFIGURATION
// ============================================================================
/**
 * Get the master workbook ID from configuration
 * Set this in Config.gs SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID
 *
 * @return {string|null} Master workbook ID or null if not configured
 */
function getMasterWorkbookId() {
    if (typeof CONFIG !== 'undefined' && CONFIG.SYSTEM && CONFIG.SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID) {
        return CONFIG.SYSTEM.SHARED_SEQUENCE_WORKBOOK_ID;
    }
    // Fallback: Check System Settings sheet
    try {
        const masterId = getSystemSetting('SHARED_SEQUENCE_WORKBOOK_ID');
        if (masterId)
            return masterId;
    }
    catch (e) {
        // Ignore errors
    }
    return null;
}
/**
 * Check if shared sequence system is enabled
 *
 * @return {boolean} True if shared sequences are enabled
 */
function isSharedSequenceEnabled() {
    const masterId = getMasterWorkbookId();
    return masterId !== null && masterId !== '';
}
// ============================================================================
// MASTER WORKBOOK ACCESS
// ============================================================================
/**
 * Get the master workbook (for sequence storage)
 *
 * @return {Spreadsheet|null} Master workbook or null if unavailable
 */
function getMasterWorkbook() {
    const masterId = getMasterWorkbookId();
    if (!masterId)
        return null;
    try {
        return SpreadsheetApp.openById(masterId);
    }
    catch (e) {
        logMessage('WARN', `Cannot access master workbook: ${e.message}`);
        return null;
    }
}
/**
 * Get or create the Sequence Storage sheet in master workbook
 *
 * @param {Spreadsheet} masterWorkbook - Master workbook
 * @return {Sheet|null} Sequence Storage sheet
 */
function getSequenceStorageSheet(masterWorkbook) {
    if (!masterWorkbook)
        return null;
    const sheetName = 'Sequence Storage';
    let sheet = masterWorkbook.getSheetByName(sheetName);
    if (!sheet) {
        // Create the sheet with headers
        sheet = masterWorkbook.insertSheet(sheetName);
        sheet.getRange(1, 1, 1, 3).setValues([['Key', 'Value', 'Last Updated']]);
        sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
        sheet.setFrozenRows(1);
        // Protect the sheet (read-only for most users)
        try {
            const protection = sheet.protect().setDescription('Sequence Storage - Auto-managed');
            protection.removeEditors(protection.getEditors());
            // Note: Admin should be added manually or via script
        }
        catch (e) {
            // Protection may fail if user doesn't have permission
            logMessage('WARN', `Could not protect sequence storage sheet: ${e.message}`);
        }
    }
    return sheet;
}
// ============================================================================
// SEQUENCE OPERATIONS WITH LOCKING
// ============================================================================
/**
 * Get next sequence number from shared storage with locking
 *
 * @param {string} plantCode - 4-character plant code
 * @param {string} meetingTypeCode - Meeting type code (BW/EM/TR/QR/etc.)
 * @param {string} yyddd - YY + Julian day (e.g., 25050)
 * @return {number} Next sequence number
 */
function getNextSharedActionSequence(plantCode, meetingTypeCode, yyddd) {
    const type = String(meetingTypeCode || 'BW').trim().toUpperCase();
    const key = `ACTION_SEQ_${plantCode}_${type}${yyddd}`;
    const maxRetries = 3;
    const retryDelay = 500; // milliseconds
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
        try {
            const masterWorkbook = getMasterWorkbook();
            if (!masterWorkbook) {
                // Fallback to local storage
                return getNextLocalActionSequence(plantCode, type, yyddd);
            }
            const sheet = getSequenceStorageSheet(masterWorkbook);
            if (!sheet) {
                return getNextLocalActionSequence(plantCode, type, yyddd);
            }
            // Try to acquire lock
            const lockAcquired = acquireSequenceLock(masterWorkbook, key);
            if (!lockAcquired) {
                if (attempt < maxRetries) {
                    Utilities.sleep(retryDelay * attempt); // Exponential backoff
                    continue;
                }
                // If lock fails after retries, fallback to local
                logMessage('WARN', `Could not acquire lock for ${key} after ${maxRetries} attempts`);
                return getNextLocalActionSequence(plantCode, type, yyddd);
            }
            try {
                // Read current sequence
                let currentSequence = readSequenceFromMaster(sheet, key);
                const exists = sequenceKeyExistsInMaster_(sheet, key);
                if (!exists) {
                    // Seed from existing data in the master workbook (prevents duplicates when merging into a workbook with history)
                    currentSequence = findMaxExistingSequenceInWorkbook_(masterWorkbook, plantCode, type, yyddd);
                }
                // Increment
                const nextSequence = currentSequence + 1;
                // Write back
                writeSequenceToMaster(sheet, key, nextSequence);
                return nextSequence;
            }
            finally {
                // Always release lock
                releaseSequenceLock(masterWorkbook, key);
            }
        }
        catch (e) {
            logMessage('ERROR', `Error getting shared sequence (attempt ${attempt}): ${e.message}`);
            if (attempt === maxRetries) {
                // Fallback to local storage on final failure
                logMessage('INFO', `Falling back to local sequence storage for ${key}`);
                return getNextLocalActionSequence(plantCode, type, yyddd);
            }
            Utilities.sleep(retryDelay * attempt);
        }
    }
    // Should never reach here, but fallback just in case
    return getNextLocalActionSequence(plantCode, type, yyddd);
}
function sequenceKeyExistsInMaster_(sheet, key) {
    try {
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === key)
                return true;
        }
    }
    catch (e) { }
    return false;
}
function findMaxExistingSequenceInWorkbook_(workbook, plantCode, meetingTypeCode, yyddd) {
    try {
        const ss = workbook;
        const type = String(meetingTypeCode || 'BW').trim().toUpperCase();
        const prefix = `${plantCode}-${type}${yyddd}-`;
        let max = 0;
        // Scan zone tracker sheets in this workbook (source of truth)
        const zoneSheetNames = Object.values((typeof CONFIG !== 'undefined' && CONFIG.ZONE_SHEETS) ? CONFIG.ZONE_SHEETS : {})
            .filter(Boolean);
        for (const name of zoneSheetNames) {
            const sheet = ss.getSheetByName(name);
            if (!sheet)
                continue;
            const lastRow = sheet.getLastRow();
            if (lastRow < 2)
                continue;
            const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
            for (let i = 0; i < ids.length; i++) {
                const id = String(ids[i][0] || '').trim();
                if (!id || id.indexOf(prefix) !== 0)
                    continue;
                const tail = id.substring(prefix.length);
                const n = parseInt(tail, 10);
                if (!isNaN(n) && n > max)
                    max = n;
            }
        }
        return max;
    }
    catch (e) {
        return 0;
    }
}
/**
 * Read sequence value from master workbook
 *
 * @param {Sheet} sheet - Sequence Storage sheet
 * @param {string} key - Sequence key
 * @return {number} Current sequence value (0 if not found)
 */
function readSequenceFromMaster(sheet, key) {
    const data = sheet.getDataRange().getValues();
    // Skip header row
    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === key) {
            return parseInt(data[i][1] || '0', 10);
        }
    }
    return 0; // Not found, start at 0
}
/**
 * Write sequence value to master workbook
 *
 * @param {Sheet} sheet - Sequence Storage sheet
 * @param {string} key - Sequence key
 * @param {number} value - Sequence value
 */
function writeSequenceToMaster(sheet, key, value) {
    const data = sheet.getDataRange().getValues();
    let found = false;
    // Check if key exists
    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === key) {
            // Update existing row
            sheet.getRange(i + 1, 2).setValue(value);
            sheet.getRange(i + 1, 3).setValue(new Date());
            found = true;
            break;
        }
    }
    if (!found) {
        // Append new row
        const lastRow = sheet.getLastRow();
        sheet.getRange(lastRow + 1, 1, 1, 3).setValues([[key, value, new Date()]]);
    }
    SpreadsheetApp.flush();
}
// ============================================================================
// LOCK MECHANISM
// ============================================================================
/**
 * Acquire a lock for sequence access (prevents race conditions)
 * Uses a "Lock" sheet with timestamp-based locking
 *
 * @param {Spreadsheet} masterWorkbook - Master workbook
 * @param {string} key - Sequence key to lock
 * @return {boolean} True if lock acquired
 */
function acquireSequenceLock(masterWorkbook, key) {
    try {
        const lockSheetName = 'Sequence Locks';
        let lockSheet = masterWorkbook.getSheetByName(lockSheetName);
        if (!lockSheet) {
            lockSheet = masterWorkbook.insertSheet(lockSheetName);
            lockSheet.getRange(1, 1, 1, 3).setValues([['Key', 'Lock Time', 'Locked By']]);
            lockSheet.getRange(1, 1, 1, 3).setFontWeight('bold');
        }
        const lockTimeout = 30000; // 30 seconds - locks expire after this
        const now = new Date().getTime();
        const lockKey = `LOCK_${key}`;
        // Check for existing lock
        const data = lockSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === lockKey) {
                const lockTime = new Date(data[i][1]).getTime();
                const lockAge = now - lockTime;
                if (lockAge < lockTimeout) {
                    // Lock still active
                    return false;
                }
                else {
                    // Lock expired, remove it
                    lockSheet.deleteRow(i + 1);
                    break;
                }
            }
        }
        // Create new lock
        const lastRow = lockSheet.getLastRow();
        const currentUser = Session.getActiveUser().getEmail();
        lockSheet.getRange(lastRow + 1, 1, 1, 3).setValues([[lockKey, new Date(), currentUser]]);
        SpreadsheetApp.flush();
        return true;
    }
    catch (e) {
        logMessage('ERROR', `Error acquiring lock: ${e.message}`);
        return false;
    }
}
/**
 * Release a sequence lock
 *
 * @param {Spreadsheet} masterWorkbook - Master workbook
 * @param {string} key - Sequence key to unlock
 */
function releaseSequenceLock(masterWorkbook, key) {
    try {
        const lockSheet = masterWorkbook.getSheetByName('Sequence Locks');
        if (!lockSheet)
            return;
        const lockKey = `LOCK_${key}`;
        const data = lockSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === lockKey) {
                lockSheet.deleteRow(i + 1);
                SpreadsheetApp.flush();
                break;
            }
        }
    }
    catch (e) {
        logMessage('WARN', `Error releasing lock: ${e.message}`);
    }
}
// ============================================================================
// LOCAL FALLBACK
// ============================================================================
/**
 * Get next sequence from local storage (fallback)
 *
 * @param {string} plantCode - 4-character plant code
 * @param {string} year - 2-digit year
 * @return {number} Next sequence number
 */
function getNextLocalActionSequence(plantCode, meetingTypeCode, yyddd) {
    const props = PropertiesService.getScriptProperties();
    const type = String(meetingTypeCode || 'BW').trim().toUpperCase();
    const key = `ACTION_SEQ_${plantCode}_${type}${yyddd}`;
    const existing = props.getProperty(key);
    let sequence = parseInt(existing || '0', 10);
    if (!existing) {
        // Seed from current workbook's data to avoid duplicates after merges
        try {
            const ss = SpreadsheetApp.getActiveSpreadsheet();
            sequence = findMaxExistingSequenceInWorkbook_(ss, plantCode, type, yyddd);
        }
        catch (e) { }
    }
    sequence++;
    props.setProperty(key, String(sequence));
    return sequence;
}
// ============================================================================
// SYNCHRONIZATION UTILITIES
// ============================================================================
/**
 * Sync local sequences to master workbook
 * Useful for initial setup or recovery
 */
function syncLocalSequencesToMaster() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    if (!isSharedSequenceEnabled()) {
        SpreadsheetApp.getUi().alert('Shared sequences are not enabled. Configure SHARED_SEQUENCE_WORKBOOK_ID first.');
        return;
    }
    const masterWorkbook = getMasterWorkbook();
    if (!masterWorkbook) {
        SpreadsheetApp.getUi().alert('Cannot access master workbook. Check permissions and workbook ID.');
        return;
    }
    const sheet = getSequenceStorageSheet(masterWorkbook);
    if (!sheet) {
        SpreadsheetApp.getUi().alert('Cannot access sequence storage sheet.');
        return;
    }
    const props = PropertiesService.getScriptProperties();
    const keys = props.getKeys();
    let synced = 0;
    keys.forEach(key => {
        if (key.startsWith('ACTION_SEQ_')) {
            const value = parseInt(props.getProperty(key) || '0', 10);
            const masterValue = readSequenceFromMaster(sheet, key);
            // Use the higher value to avoid duplicates
            const finalValue = Math.max(value, masterValue);
            if (finalValue > masterValue) {
                writeSequenceToMaster(sheet, key, finalValue);
                synced++;
            }
        }
    });
    SpreadsheetApp.getUi().alert(`Synced ${synced} sequence(s) to master workbook.`);
}
/**
 * Sync master sequences to local storage
 * Useful for recovery or when switching back to local mode
 */
function syncMasterSequencesToLocal() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    if (!isSharedSequenceEnabled()) {
        SpreadsheetApp.getUi().alert('Shared sequences are not enabled.');
        return;
    }
    const masterWorkbook = getMasterWorkbook();
    if (!masterWorkbook) {
        SpreadsheetApp.getUi().alert('Cannot access master workbook.');
        return;
    }
    const sheet = getSequenceStorageSheet(masterWorkbook);
    if (!sheet) {
        SpreadsheetApp.getUi().alert('Cannot access sequence storage sheet.');
        return;
    }
    const props = PropertiesService.getScriptProperties();
    const data = sheet.getDataRange().getValues();
    let synced = 0;
    // Skip header row
    for (let i = 1; i < data.length; i++) {
        const key = data[i][0];
        const value = data[i][1];
        if (key && key.startsWith('ACTION_SEQ_')) {
            const masterValue = parseInt(value || '0', 10);
            const localValue = parseInt(props.getProperty(key) || '0', 10);
            // Use the higher value
            const finalValue = Math.max(masterValue, localValue);
            if (finalValue > localValue) {
                props.setProperty(key, String(finalValue));
                synced++;
            }
        }
    }
    SpreadsheetApp.getUi().alert(`Synced ${synced} sequence(s) from master workbook.`);
}
