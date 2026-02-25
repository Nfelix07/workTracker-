/**
 * ============================================================================
 * IDGENERATORS.GS - UNIQUE ID GENERATION MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Generates unique identifiers for:
 * - Action IDs: BOZR-BW25011-0002 (PlantCode-MeetingType+YYDDD-YearlySequence)
 *   (YYDDD = Year + Julian day, Sequence continues throughout the year)
 * - Meeting IDs: BOZR-BW25324 (Plant-Type-Year-DayOfYear)
 * - Work Orders: BOZR-2025-001234 (validation only)
 * - MOC Numbers: MOC-2025-0001 (if MOC tracking enabled)
 *
 * @version 2.1.0
 * @requires Config.gs
 * ============================================================================
 */
// ============================================================================
// ACTION ID GENERATION
// ============================================================================
/**
 * Generate a unique Action ID
 * Format: BOZR-BW25011-0002 (Plant code - Meeting type + YYDDD - Sequence)
 *
 * Notes:
 * - Meeting type is typically "BW" (biweekly) but can vary (EM/TR/QR/etc.)
 * - YYDDD = Year (2-digit) + Julian day (3-digit, 001-366)
 * - Sequence continues throughout the year (not reset daily)
 *
 * @param {string} plantName - Plant name
 * @param {string=} meetingTypeCode - Source/type code (BW/EM/TR/QR/etc.), default BW
 * @param {Date=} meetingDate - Date used for YYDDD (default: today)
 * @return {string} Unique Action ID
 */
function generateActionId(plantName, meetingTypeCode = undefined, meetingDate = undefined) {
    const plant = getPlantConfig(plantName);
    if (!plant) {
        throw new Error(`Invalid plant: ${plantName}`);
    }
    const plantCode = plant.code;
    const type = normalizeActionSourceCode_(meetingTypeCode);
    const date = meetingDate || new Date();
    // YY + Julian day (DDD)
    const yy = String(date.getFullYear()).slice(-2);
    const ddd = String(getDayOfYear(date)).padStart(3, '0');
    const yyddd = `${yy}${ddd}`; // e.g., 25011
    // Get next sequence number (scoped to plant + type + year only - never resets daily)
    const sequence = getNextActionSequence(plantCode, type, yy);
    // Format: BOZR-BW25011-0002
    const actionId = `${plantCode}-${type}${yyddd}-${String(sequence).padStart(4, '0')}`;
    if (CONFIG.SYSTEM.DEBUG_MODE) {
        logMessage('INFO', `Generated Action ID: ${actionId}`);
    }
    return actionId;
}
/**
 * Normalize/validate the Action ID source/type code.
 * Prefer configured SOURCE_TYPES (Config.gs), but allow additional codes if they match the pattern.
 * @param {string} raw
 * @return {string}
 */
function normalizeActionSourceCode_(raw) {
    const fallback = (typeof DEFAULT_SOURCE !== 'undefined' && DEFAULT_SOURCE) ? DEFAULT_SOURCE : 'BW';
    const code = String(raw || '').trim().toUpperCase();
    if (!code)
        return fallback;
    try {
        if (typeof SOURCE_TYPES !== 'undefined' && SOURCE_TYPES) {
            if (Object.prototype.hasOwnProperty.call(SOURCE_TYPES, code)) {
                return SOURCE_TYPES[code].code || code;
            }
            const match = Object.values(SOURCE_TYPES).find(t => t && t.code === code);
            if (match && match.code)
                return match.code;
        }
    }
    catch (e) { }
    // Allow additional org-defined codes without code changes
    if (/^[A-Z0-9]{2,10}$/.test(code))
        return code;
    logMessage('WARN', `Invalid source/type code "${raw}", falling back to ${fallback}`);
    return fallback;
}
/**
 * Get the next sequence number for a plant + meetingType + year combination
 * Uses shared sequence manager if enabled, otherwise falls back to local storage
 * Sequence continues throughout the year (not reset daily).
 *
 * @param {string} plantCode - 4-character plant code
 * @param {string} meetingTypeCode - Meeting type code (BW/EM/TR/QR/etc.)
 * @param {string} yy - 2-digit year (e.g., 25)
 * @return {number} Next sequence number
 */
function getNextActionSequence(plantCode, meetingTypeCode, yy) {
    // Check if shared sequence system is enabled
    if (typeof isSharedSequenceEnabled === 'function' && isSharedSequenceEnabled()) {
        try {
            return getNextSharedActionSequence(plantCode, meetingTypeCode, yy);
        }
        catch (e) {
            // If shared system fails, fall back to local
            logMessage('WARN', `Shared sequence failed, using local: ${e.message}`);
        }
    }
    // Local storage fallback
    if (typeof getNextLocalActionSequence === 'function') {
        return getNextLocalActionSequence(plantCode, meetingTypeCode, yy);
    }
    const props = PropertiesService.getScriptProperties();
    const key = `ACTION_SEQ_${plantCode}_${String(meetingTypeCode).toUpperCase()}_${yy}`;
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        const existingRaw = props.getProperty(key);
        let sequence = parseInt(existingRaw || '0', 10);
        // If this counter has never been used, seed from Zone Trackers to avoid duplicates
        if (existingRaw === null) {
            sequence = findMaxActionSequenceInTrackers_(plantCode, meetingTypeCode, yy);
        }
        sequence++;
        props.setProperty(key, String(sequence));
        return sequence;
    }
    finally {
        try {
            lock.releaseLock();
        }
        catch (e) { }
    }
}

/**
 * Get Zone Tracker sheet names from configuration (preferred) with fallbacks.
 * @return {string[]} Sheet names
 */
function getZoneTrackerSheetNames_() {
    const names = [];
    try {
        if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.ZONE_SHEETS) {
            names.push(...Object.values(CONFIG.ZONE_SHEETS));
        }
    }
    catch (e) { }
    if (!names.length) {
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SHEET_NAMES) {
                names.push(
                    CONFIG.SHEET_NAMES.EAST_ZONE,
                    CONFIG.SHEET_NAMES.CENTRAL_ZONE,
                    CONFIG.SHEET_NAMES.SOUTH_ZONE,
                    CONFIG.SHEET_NAMES.WEST_ZONE
                );
            }
        }
        catch (e) { }
    }
    return names.filter(Boolean);
}

/**
 * Find the maximum action sequence number in Zone Trackers for a plant/type/year
 * Format: BOZR-BW25011-0002 (Plant-TypeYYDDD-Seq)
 * Scans all IDs for the given plant/type/year regardless of day
 *
 * @param {string} plantCode - Plant code
 * @param {string} meetingTypeCode - Meeting type code
 * @param {string} yy - 2-digit year
 * @return {number} Maximum sequence found (0 if none)
 */
function findMaxActionSequenceInTrackers_(plantCode, meetingTypeCode, yy) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const zoneSheets = getZoneTrackerSheetNames_();
        // Pattern: PLANT-TYPEYYDDD-SEQ (e.g., BOZR-BW25011-0002)
        // Match any day (DDD) for the given year
        const pattern = new RegExp(`^${plantCode}-${meetingTypeCode}${yy}\\d{3}-(\\d{4})$`);
        let max = 0;
        for (const sheetName of zoneSheets) {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet) continue;
            const lastRow = sheet.getLastRow();
            if (lastRow < 2) continue;
            const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
            for (let i = 0; i < ids.length; i++) {
                const id = String(ids[i][0] || '').trim();
                if (!id) continue;
                const match = id.match(pattern);
                if (match) {
                    const n = parseInt(match[1], 10);
                    if (!isNaN(n)) max = Math.max(max, n);
                }
            }
        }
        return max;
    }
    catch (e) {
        return 0;
    }
}
/**
 * Validate an Action ID format
 * Format: BOZR-BW25011-0002 (Plant-TypeYYDDD-Seq)
 *
 * @param {string} actionId - Action ID to validate
 * @return {boolean} True if valid format
 */
function isValidActionId(actionId) {
    if (!actionId)
        return false;
    const s = String(actionId).trim();
    // Standard format: BOZR-BW25011-0002 (Plant-TypeYYDDD-Seq)
    if (/^[A-Z]{4}-[A-Z0-9]{2,10}\d{5}-\d{4}$/.test(s))
        return true;
    // Legacy zone format (kept for backwards compatibility): E-BOZR-25-0001
    if (/^[A-Z]-[A-Z]{4}-\d{2}-\d{4}$/.test(s))
        return true;
    return false;
}
/**
 * Parse an Action ID into components
 * Format: BOZR-BW25011-0002 (Plant-TypeYYDDD-Seq)
 *
 * @param {string} actionId - Action ID to parse
 * @return {Object|null} Parsed components or null if invalid
 */
function parseActionId(actionId) {
    if (!isValidActionId(actionId))
        return null;
    const s = String(actionId).trim();
    // Standard format: PLANT-TYPEYYDDD-SEQ
    // Example: BOZR-BW25011-0002
    const match = s.match(/^([A-Z]{4})-([A-Z0-9]{2,10})(\d{5})-(\d{4})$/);
    if (match) {
        const yyddd = match[3];
        return {
            format: 'PLANT_TYPE_YYDDD_SEQ',
            plantCode: match[1],
            sourceCode: match[2],
            yyddd,
            year: yyddd.substring(0, 2),
            fullYear: '20' + yyddd.substring(0, 2),
            dayOfYear: parseInt(yyddd.substring(2), 10),
            sequence: parseInt(match[4], 10)
        };
    }
    // Legacy zone format: Z-PLANT-YY-SEQ
    const parts = s.split('-');
    return {
        format: 'ZONE_PLANT_YY_SEQ',
        zoneCode: parts[0],
        plantCode: parts[1],
        year: parts[2],
        sequence: parseInt(parts[3], 10),
        fullYear: '20' + parts[2]
    };
}
// ============================================================================
// MEETING ID GENERATION
// ============================================================================
/**
 * Generate a unique Meeting ID
 * Format: BOZR-BW25324 (Plant code - Meeting type + Year + Day of year)
 *
 * @param {string} plantName - Plant name
 * @param {string} meetingTypeCode - Meeting type code (BW, EM, TR, QR)
 * @param {Date} [meetingDate] - Meeting date (defaults to today)
 * @return {string} Unique Meeting ID
 */
function generateMeetingId(plantName, meetingTypeCode = 'BW', meetingDate = undefined) {
    const plant = getPlantConfig(plantName);
    if (!plant) {
        throw new Error(`Invalid plant: ${plantName}`);
    }
    if (!isValidMeetingType(meetingTypeCode)) {
        throw new Error(`Invalid meeting type: ${meetingTypeCode}`);
    }
    const date = meetingDate || new Date();
    const plantCode = plant.code;
    // Calculate year (2-digit) and day of year
    const year = String(date.getFullYear()).slice(-2);
    const dayOfYear = getDayOfYear(date);
    // Check for duplicate meetings on same day
    const sequence = getMeetingSequenceForDay(plantCode, meetingTypeCode, year, dayOfYear);
    // Format: BOZR-BW25324 or BOZR-BW25324-2 if second meeting same day
    let meetingId = `${plantCode}-${meetingTypeCode}${year}${String(dayOfYear).padStart(3, '0')}`;
    if (sequence > 1) {
        meetingId += `-${sequence}`;
    }
    if (CONFIG.SYSTEM.DEBUG_MODE) {
        logMessage('INFO', `Generated Meeting ID: ${meetingId}`);
    }
    return meetingId;
}
/**
 * Calculate day of year (1-365/366)
 * Uses configured timezone
 *
 * @param {Date} date - Date to calculate
 * @return {number} Day of year (1-based)
 */
function getDayOfYear(date) {
    // Get start of year
    const startOfYear = new Date(date.getFullYear(), 0, 1);
    // Calculate difference in days
    const diffTime = date.getTime() - startOfYear.getTime();
    const diffDays = Math.floor(diffTime / (1000 * 60 * 60 * 24));
    return diffDays + 1; // 1-based
}
/**
 * Get meeting sequence for a specific day (handles multiple meetings same day)
 *
 * @param {string} plantCode - Plant code
 * @param {string} meetingType - Meeting type code
 * @param {string} year - 2-digit year
 * @param {number} dayOfYear - Day of year
 * @return {number} Sequence number for this day
 */
function getMeetingSequenceForDay(plantCode, meetingType, year, dayOfYear) {
    const props = PropertiesService.getScriptProperties();
    const key = `MTG_SEQ_${plantCode}_${meetingType}_${year}_${dayOfYear}`;
    const lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000);
        const existingRaw = props.getProperty(key);
        let sequence = parseInt(existingRaw || '0', 10);
        // If this counter has never been used, seed from Meeting Log to avoid duplicates
        if (existingRaw === null) {
            sequence = findMaxMeetingSequenceInLog_(plantCode, meetingType, year, dayOfYear);
        }
        sequence++;
        props.setProperty(key, String(sequence));
        return sequence;
    }
    finally {
        try {
            lock.releaseLock();
        }
        catch (e) { }
    }
}
/**
 * Find the maximum meeting sequence number in the Meeting Log for a plant/type/year/day
 *
 * @param {string} plantCode - Plant code
 * @param {string} meetingType - Meeting type code
 * @param {string} year - 2-digit year
 * @param {number} dayOfYear - Day of year
 * @return {number} Maximum sequence found (0 if none)
 */
function findMaxMeetingSequenceInLog_(plantCode, meetingType, year, dayOfYear) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MEETING_LOG);
        if (!sheet)
            return 0;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return 0;
        const base = `${plantCode}-${meetingType}${year}${String(dayOfYear).padStart(3, '0')}`; // e.g., BOZR-BW25050
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
        let max = 0;
        for (let i = 0; i < ids.length; i++) {
            const id = String(ids[i][0] || '').trim();
            if (!id)
                continue;
            if (id === base) {
                max = Math.max(max, 1);
                continue;
            }
            if (id.indexOf(base + '-') !== 0)
                continue;
            const suffix = id.substring((base + '-').length);
            const n = parseInt(suffix, 10);
            if (!isNaN(n))
                max = Math.max(max, n);
        }
        return max;
    }
    catch (e) {
        return 0;
    }
}
/**
 * Validate a Meeting ID format
 *
 * @param {string} meetingId - Meeting ID to validate
 * @return {boolean} True if valid format
 */
function isValidMeetingId(meetingId) {
    if (!meetingId)
        return false;
    // BOZR-BW25324 or BOZR-BW25324-2
    return /^[A-Z]{4}-[A-Z]{2}\d{5}(-\d+)?$/.test(meetingId);
}
/**
 * Parse a Meeting ID into components
 *
 * @param {string} meetingId - Meeting ID to parse
 * @return {Object|null} Parsed components or null if invalid
 */
function parseMeetingId(meetingId) {
    if (!isValidMeetingId(meetingId))
        return null;
    // Handle sequence suffix
    let baseMeetingId = meetingId;
    let sequence = 1;
    if (meetingId.includes('-', 5)) {
        const parts = meetingId.split('-');
        baseMeetingId = parts[0] + '-' + parts[1].substring(0, 7);
        sequence = parseInt(parts[2] || '1', 10);
    }
    const parts = baseMeetingId.split('-');
    const typeYearDay = parts[1];
    return {
        plantCode: parts[0],
        meetingType: typeYearDay.substring(0, 2),
        year: typeYearDay.substring(2, 4),
        dayOfYear: parseInt(typeYearDay.substring(4), 10),
        sequence: sequence,
        fullYear: '20' + typeYearDay.substring(2, 4)
    };
}
/**
 * Get date from Meeting ID
 *
 * @param {string} meetingId - Meeting ID to parse
 * @return {Date|null} Meeting date or null if invalid
 */
function getDateFromMeetingId(meetingId) {
    const parsed = parseMeetingId(meetingId);
    if (!parsed)
        return null;
    const year = parseInt(parsed.fullYear, 10);
    const startOfYear = new Date(year, 0, 1);
    // Add days to get to the correct date
    const date = new Date(startOfYear);
    date.setDate(date.getDate() + parsed.dayOfYear - 1);
    return date;
}
// ============================================================================
// WORK ORDER ID (VALIDATION ONLY - Generated in SAP)
// ============================================================================
/**
 * Validate SAP Work Order format
 * Format: BOZR-2025-001234
 *
 * @param {string} workOrder - Work order number
 * @return {boolean} True if valid format
 */
function isValidWorkOrder(workOrder) {
    if (!workOrder || !isFeatureEnabled('WORK_ORDER_LINKING'))
        return true; // Skip if feature disabled
    return CONFIG.SAP.WO_PATTERN.test(workOrder);
}
/**
 * Parse a Work Order number
 *
 * @param {string} workOrder - Work order to parse
 * @return {Object|null} Parsed components or null if invalid
 */
function parseWorkOrder(workOrder) {
    if (!isValidWorkOrder(workOrder))
        return null;
    const parts = workOrder.split('-');
    return {
        plantCode: parts[0],
        year: parts[1],
        number: parts[2]
    };
}
/**
 * Format a Work Order number (for display consistency)
 *
 * @param {string} plantCode - 4-character plant code
 * @param {string} year - 4-digit year
 * @param {string} number - 6-digit sequence number
 * @return {string} Formatted work order
 */
function formatWorkOrder(plantCode, year, number) {
    const paddedNumber = String(number).padStart(6, '0');
    return `${plantCode}-${year}-${paddedNumber}`;
}
// ============================================================================
// MOC NUMBER GENERATION
// ============================================================================
/**
 * Generate a MOC Number (if MOC tracking enabled)
 * Format: MOC-2025-0001
 *
 * @return {string} MOC number
 */
function generateMOCNumber() {
    if (!isFeatureEnabled('MOC_TRACKING')) {
        throw new Error('MOC tracking is not enabled');
    }
    const year = new Date().getFullYear();
    const sequence = getNextMOCSequence(year);
    return `MOC-${year}-${String(sequence).padStart(4, '0')}`;
}
/**
 * Get next MOC sequence number
 *
 * @param {number} year - Year
 * @return {number} Next sequence number
 */
function getNextMOCSequence(year) {
    const props = PropertiesService.getScriptProperties();
    const key = `MOC_SEQ_${year}`;
    let sequence = parseInt(props.getProperty(key) || '0', 10);
    sequence++;
    props.setProperty(key, String(sequence));
    return sequence;
}
/**
 * Validate MOC Number format
 *
 * @param {string} mocNumber - MOC number to validate
 * @return {boolean} True if valid
 */
function isValidMOCNumber(mocNumber) {
    if (!mocNumber)
        return true; // Empty is OK
    return /^MOC-\d{4}-\d{4}$/.test(mocNumber);
}
// ============================================================================
// SEQUENCE MANAGEMENT
// ============================================================================
/**
 * Reset all sequences (use with caution - typically for testing only)
 */
function resetAllSequences() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert('⚠️ Reset All Sequences', 'This will reset all ID counters. This is typically only used for testing. Are you sure?', ui.ButtonSet.YES_NO);
    if (response === ui.Button.YES) {
        const props = PropertiesService.getScriptProperties();
        const keys = props.getKeys();
        keys.forEach(key => {
            if (key.startsWith('ACTION_SEQ_') ||
                key.startsWith('MTG_SEQ_') ||
                key.startsWith('MOC_SEQ_')) {
                props.deleteProperty(key);
            }
        });
        logMessage('INFO', 'All sequences reset');
        ui.alert('✅ Sequences Reset', 'All ID sequences have been reset.', ui.ButtonSet.OK);
    }
}
/**
 * View current sequence values (for debugging)
 *
 * @return {Object} Current sequence values
 */
function viewSequences() {
    const props = PropertiesService.getScriptProperties();
    const keys = props.getKeys();
    const sequences = {};
    keys.forEach(key => {
        if (key.startsWith('ACTION_SEQ_') ||
            key.startsWith('MTG_SEQ_') ||
            key.startsWith('MOC_SEQ_')) {
            sequences[key] = props.getProperty(key);
        }
    });
    return sequences;
}
/**
 * Set a specific sequence value (for recovery/migration)
 *
 * @param {string} type - Sequence type (ACTION, MTG, MOC)
 * @param {string} identifier - Full identifier (e.g., BOZR_25)
 * @param {number} value - Value to set
 */
function setSequence(type, identifier, value) {
    const props = PropertiesService.getScriptProperties();
    const key = `${type}_SEQ_${identifier}`;
    props.setProperty(key, String(value));
    logMessage('INFO', `Set sequence ${key} to ${value}`);
}
// ============================================================================
// MIGRATION: WEEK-BASED TO DAY-BASED ACTION IDS
// ============================================================================

/**
 * Check if an action ID appears to use week-based format (week 001-052) vs day-based (day 001-366)
 * Week-based IDs will have day portion <= 52, which is a strong indicator of week format
 *
 * @param {string} actionId - Action ID to check
 * @param {Object=} parsedCache - Optional pre-parsed result to avoid re-parsing
 * @return {Object|false} Parsed result if week-based, false otherwise
 */
function isLikelyWeekBasedId(actionId, parsedCache) {
  const parsed = parsedCache || parseActionId(actionId);
  if (!parsed || parsed.format !== 'PLANT_TYPE_YYDDD_SEQ') return false;

  // Day of year portion - if it's <= 52, it's likely a week number
  // Days 1-52 could be valid (Jan 1 - Feb 21), but if combined with other context
  // like the date entered being much later, it's likely week-based
  const dayPortion = parsed.dayOfYear;
  return (dayPortion >= 1 && dayPortion <= 52) ? parsed : false;
}

/**
 * Convert a week-based action ID to day-based using the actual date
 *
 * @param {Object} parsed - Pre-parsed action ID components
 * @param {Date} actualDate - The actual date the action was created
 * @return {string} Corrected action ID with day-of-year (e.g., BOZR-BW25050-0001 for day 50)
 */
function convertWeekBasedToDateBased(parsed, actualDate) {
  // Calculate correct day of year from actual date
  const yy = String(actualDate.getFullYear()).slice(-2);
  const ddd = String(getDayOfYear(actualDate)).padStart(3, '0');

  // Rebuild the action ID with correct day-of-year
  return `${parsed.plantCode}-${parsed.sourceCode}${yy}${ddd}-${String(parsed.sequence).padStart(4, '0')}`;
}

/**
 * Core migration scanner - shared between preview and execute
 * Optimized: batch reads, single parse per ID, collects updates for batch writes
 *
 * @param {Spreadsheet} ss - Spreadsheet to scan
 * @return {Object} Scan results with changes grouped by sheet for batch updates
 */
function scanWeekBasedIds_(ss) {
  const results = {
    totalScanned: 0,
    proposedChanges: [],
    errors: [],
    bySheet: {} // sheetName -> {changes: [], colAData: []} for batch updates without re-reading
  };

  const zoneSheets = getZoneTrackerSheetNames_();

  for (const sheetName of zoneSheets) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    // Batch read: Action ID (column A) and Date Entered (column B)
    const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const sheetChanges = [];
    // Keep column A data for direct modification (avoids re-read during execute)
    const colAData = data.map(row => [row[0]]);

    for (let i = 0; i < data.length; i++) {
      const actionId = String(data[i][0] || '').trim();
      if (!actionId) continue;

      results.totalScanned++;
      const dateEntered = data[i][1];

      // Parse once, reuse for detection and conversion
      const parsed = parseActionId(actionId);
      const weekBasedParsed = isLikelyWeekBasedId(actionId, parsed);
      if (!weekBasedParsed) continue;

      // Validate date
      if (!dateEntered || !(dateEntered instanceof Date) || isNaN(dateEntered.getTime())) {
        results.errors.push({
          sheet: sheetName,
          row: i + 2,
          actionId: actionId,
          error: 'Missing or invalid Date Entered'
        });
        continue;
      }

      try {
        const newActionId = convertWeekBasedToDateBased(weekBasedParsed, dateEntered);

        if (newActionId !== actionId) {
          const change = {
            sheet: sheetName,
            row: i + 2,
            rowIndex: i,
            oldActionId: actionId,
            newActionId: newActionId,
            dateEntered: dateEntered,
            oldDayPortion: weekBasedParsed.dayOfYear,
            newDayPortion: getDayOfYear(dateEntered)
          };
          results.proposedChanges.push(change);
          sheetChanges.push(change);
          // Pre-apply change to colAData for zero-cost write later
          colAData[i][0] = newActionId;
        }
      } catch (e) {
        results.errors.push({
          sheet: sheetName,
          row: i + 2,
          actionId: actionId,
          error: e.message
        });
      }
    }

    if (sheetChanges.length > 0) {
      results.bySheet[sheetName] = { changes: sheetChanges, colAData: colAData };
    }
  }

  return results;
}

/**
 * Preview migration changes for week-based action IDs
 * This scans all zone trackers and shows what would be changed without making changes
 *
 * @return {Object} Preview results with proposed changes
 */
function previewWeekToDateMigration() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return scanWeekBasedIds_(ss);
}

/**
 * Execute migration to convert week-based action IDs to day-based
 * Updates Zone Trackers, Action Tracker, and Meeting Log references
 * Optimized: Uses batch setValues() instead of individual cell updates
 *
 * @param {boolean} dryRun - If true, only preview changes without applying
 * @return {Object} Migration results
 */
function migrateWeekToDateActionIds(dryRun = true) {
  const ui = SpreadsheetApp.getUi();

  // Safety confirmation
  if (!dryRun) {
    const response = ui.alert(
      '⚠️ Migrate Action IDs',
      'This will update week-based action IDs to use day-of-year format.\n\n' +
      'Changes will be made to:\n' +
      '• Zone Tracker sheets (Action ID column)\n' +
      '• Action Tracker (Action ID column)\n' +
      '• Meeting Log (Action Items references)\n\n' +
      'Do you want to proceed?',
      ui.ButtonSet.YES_NO
    );

    if (response !== ui.Button.YES) {
      return { cancelled: true };
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scanResults = scanWeekBasedIds_(ss);

  // Build ID mapping for cross-sheet updates
  const idMapping = {};
  scanResults.proposedChanges.forEach(c => {
    idMapping[c.oldActionId] = c.newActionId;
  });

  if (dryRun || Object.keys(idMapping).length === 0) {
    return {
      dryRun: dryRun,
      totalScanned: scanResults.totalScanned,
      updated: scanResults.proposedChanges,
      errors: scanResults.errors,
      idMapping: idMapping
    };
  }

  // PHASE 1: Batch update Zone Trackers (source of truth)
  // Data was pre-modified during scan - just write it back
  for (const [sheetName, sheetData] of Object.entries(scanResults.bySheet)) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    // Write pre-computed colAData (changes already applied during scan)
    sheet.getRange(2, 1, sheetData.colAData.length, 1).setValues(sheetData.colAData);
  }

  // PHASE 2: Batch update Action Tracker
  const actionTrackerSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ACTION_TRACKER);
  if (actionTrackerSheet) {
    const lastRow = actionTrackerSheet.getLastRow();
    if (lastRow >= 2) {
      const actionIds = actionTrackerSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      let hasChanges = false;

      for (let i = 0; i < actionIds.length; i++) {
        const oldId = String(actionIds[i][0] || '').trim();
        if (idMapping[oldId]) {
          actionIds[i][0] = idMapping[oldId];
          hasChanges = true;
        }
      }

      if (hasChanges) {
        actionTrackerSheet.getRange(2, 1, lastRow - 1, 1).setValues(actionIds);
      }
    }
  }

  // PHASE 3: Batch update Meeting Log action references
  // Build regex for efficient bulk replacement (single pass per cell)
  const meetingLogSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MEETING_LOG);
  if (meetingLogSheet) {
    const lastRow = meetingLogSheet.getLastRow();
    if (lastRow >= 2) {
      const actionItemsCol = SCHEMA.MEETING_LOG.ACTION_ITEMS + 1;
      const actionItems = meetingLogSheet.getRange(2, actionItemsCol, lastRow - 1, 1).getValues();
      let hasChanges = false;

      // Build combined regex for all old IDs (single scan per cell vs N scans)
      const oldIds = Object.keys(idMapping);
      if (oldIds.length > 0) {
        const escapedIds = oldIds.map(id => id.replace(/[-]/g, '\\-'));
        const pattern = new RegExp(escapedIds.join('|'), 'g');

        for (let i = 0; i < actionItems.length; i++) {
          const cellValue = String(actionItems[i][0] || '');
          if (!cellValue) continue;

          const newValue = cellValue.replace(pattern, match => idMapping[match] || match);
          if (newValue !== cellValue) {
            actionItems[i][0] = newValue;
            hasChanges = true;
          }
        }
      }

      if (hasChanges) {
        meetingLogSheet.getRange(2, actionItemsCol, lastRow - 1, 1).setValues(actionItems);
      }
    }
  }

  logMessage('INFO', `Migration complete: ${scanResults.proposedChanges.length} IDs updated, ${scanResults.errors.length} errors`);

  return {
    dryRun: false,
    totalScanned: scanResults.totalScanned,
    updated: scanResults.proposedChanges,
    errors: scanResults.errors,
    idMapping: idMapping
  };
}

/**
 * Menu function to preview the migration
 */
function showMigrationPreview() {
  const ui = SpreadsheetApp.getUi();
  const preview = previewWeekToDateMigration();

  let message = `Total scanned: ${preview.totalScanned}\n`;
  message += `Proposed changes: ${preview.proposedChanges.length}\n`;
  message += `Errors: ${preview.errors.length}\n\n`;

  if (preview.proposedChanges.length > 0) {
    message += 'Sample changes (first 10):\n';
    preview.proposedChanges.slice(0, 10).forEach(change => {
      message += `  ${change.oldActionId} → ${change.newActionId}\n`;
    });

    if (preview.proposedChanges.length > 10) {
      message += `  ... and ${preview.proposedChanges.length - 10} more\n`;
    }
  }

  if (preview.errors.length > 0) {
    message += '\nErrors (first 5):\n';
    preview.errors.slice(0, 5).forEach(err => {
      message += `  Row ${err.row}: ${err.error}\n`;
    });
  }

  ui.alert('Migration Preview', message, ui.ButtonSet.OK);
  return preview;
}

/**
 * Menu function to execute the migration
 */
function executeMigration() {
  const results = migrateWeekToDateActionIds(false);

  if (results.cancelled) {
    return;
  }

  const ui = SpreadsheetApp.getUi();
  let message = `Migration complete!\n\n`;
  message += `IDs updated: ${results.updated.length}\n`;
  message += `Errors: ${results.errors.length}\n`;

  if (results.errors.length > 0) {
    message += '\nErrors encountered:\n';
    results.errors.slice(0, 5).forEach(err => {
      message += `  ${err.sheet} row ${err.row}: ${err.error}\n`;
    });
  }

  ui.alert('Migration Results', message, ui.ButtonSet.OK);
}

// ============================================================================
// TEST FUNCTION
// ============================================================================
function testIDGenerators() {
    console.log('=== ID GENERATORS TEST ===');
    // Test Action ID
    console.log('\n--- Action ID Tests ---');
    const actionId = generateActionId('Bozrah');
    console.log('Generated Action ID:', actionId);
    console.log('Valid:', isValidActionId(actionId));
    console.log('Parsed:', parseActionId(actionId));
    // Test Meeting ID
    console.log('\n--- Meeting ID Tests ---');
    const meetingId = generateMeetingId('Bozrah', 'BW');
    console.log('Generated Meeting ID:', meetingId);
    console.log('Valid:', isValidMeetingId(meetingId));
    console.log('Parsed:', parseMeetingId(meetingId));
    console.log('Date:', getDateFromMeetingId(meetingId));
    // Test Work Order validation
    console.log('\n--- Work Order Tests ---');
    console.log('Valid WO (BOZR-2025-001234):', isValidWorkOrder('BOZR-2025-001234'));
    console.log('Invalid WO:', isValidWorkOrder('INVALID'));
    // Test Day of Year
    console.log('\n--- Day of Year Tests ---');
    console.log('Today day of year:', getDayOfYear(new Date()));
    console.log('Jan 1 day of year:', getDayOfYear(new Date(2025, 0, 1)));
    console.log('Dec 31 day of year:', getDayOfYear(new Date(2025, 11, 31)));
    // View sequences
    console.log('\n--- Current Sequences ---');
    console.log(viewSequences());
    console.log('\n=== TEST COMPLETE ===');
}

