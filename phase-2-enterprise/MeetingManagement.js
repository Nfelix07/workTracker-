/**
 * ============================================================================
 * MEETINGMANAGEMENT.TS - MEETING TRACKING UI + FORM ENDPOINTS (Option B)
 * ============================================================================
 * Single-deploy version for sandbox/prod: avoids duplicate globals by delegating
 * ID generation to `IDGenerators.ts` and Meeting Log CRUD to `DataAccess.ts`.
 *
 * Required by `phase-2-enterprise/MeetingForm.html` (google.script.run.*):
 * - showMeetingForm
 * - getMeetingFormConfig
 * - previewMeetingID
 * - startMeetingSession
 * - cancelMeetingSession
 * - getPlantMeetingData
 * - getAllSafetyMoments
 * - processMeetingFormSubmission
 * - showRcaForm (stub)
 * ============================================================================
 */
// Keep TTL short to minimize staleness while removing repeated scans.
const MEETING_PLANT_CACHE_TTL_SECONDS = 180;
const MEETING_OPEN_ISSUES_LIMIT = 250;
const PLANNED_MEETING_NOTE_PREFIX = '[PLANNED]';
function normalizePlantKey_(value) {
    try {
        return String(value || '').trim().toLowerCase();
    }
    catch (e) {
        return '';
    }
}
function plantKeyMatchesAny_(valueKey, keys) {
    try {
        const v = String(valueKey || '').trim().toLowerCase();
        if (!v)
            return false;
        const list = Array.isArray(keys) ? keys : [];
        for (let i = 0; i < list.length; i++) {
            const k = String(list[i] || '').trim().toLowerCase();
            if (!k)
                continue;
            if (v === k)
                return true;
            // Allow common legacy formats like "BOZR - Bozrah" or "Bozrah (BOZR)"
            if (v.indexOf(k) >= 0)
                return true;
            // Also allow the inverse containment when keys are a combined label (e.g., "bozr - bozrah")
            if (k.indexOf(v) >= 0)
                return true;
        }
        return false;
    }
    catch (e) {
        return false;
    }
}
function getPlantMatchKeys_(plantName) {
    const keys = [];
    const nameKey = normalizePlantKey_(plantName);
    if (nameKey)
        keys.push(nameKey);
    // If plantName contains both code + name (e.g., "BOZR - Bozrah" or "Bozrah (BOZR)"),
    // add both components as match keys.
    try {
        const raw = String(plantName || '').trim();
        if (raw) {
            // Split on common separators
            const parts = raw
                .split(/[\u2013\u2014\-|/]+/g) // –, —, -, |, /
                .map(p => String(p || '').trim())
                .filter(p => p);
            parts.forEach(p => {
                const k = normalizePlantKey_(p);
                if (k && keys.indexOf(k) < 0)
                    keys.push(k);
            });
            // Extract "(CODE)" suffix/prefix
            const paren = raw.match(/\(([^)]+)\)/);
            if (paren && paren[1]) {
                const k = normalizePlantKey_(paren[1]);
                if (k && keys.indexOf(k) < 0)
                    keys.push(k);
            }
            // Also try the "name only" portion when formatted like "CODE - Name"
            if (parts.length >= 2) {
                const maybeName = parts[parts.length - 1];
                const k = normalizePlantKey_(maybeName);
                if (k && keys.indexOf(k) < 0)
                    keys.push(k);
            }
        }
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    // Also match by plant code (some older sheets/logs may store codes instead of full names).
    try {
        const rawName = String(plantName || '').trim();
        const code = (typeof PLANT_CODES !== 'undefined' && PLANT_CODES && PLANT_CODES[rawName])
            ? String(PLANT_CODES[rawName] || '').trim()
            : '';
        const codeKey = normalizePlantKey_(code);
        if (codeKey && keys.indexOf(codeKey) < 0)
            keys.push(codeKey);
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    return keys;
}
function isPlannedMeetingRecord_(meeting) {
    try {
        if (!meeting)
            return false;
        const notes = String(meeting.notes || '').trim();
        const hasPlannedTag = notes.indexOf(PLANNED_MEETING_NOTE_PREFIX) >= 0;
        // Secondary heuristic: future meeting with no issues/action items recorded yet
        const dRaw = meeting.meetingDate;
        const d = dRaw instanceof Date ? dRaw : new Date(dRaw);
        const validDate = d instanceof Date && !isNaN(d.getTime());
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const isFutureOrToday = validDate ? d.getTime() >= today.getTime() : false;
        const totalIssues = Number(meeting.totalIssues || 0);
        const actionItems = String(meeting.actionItems || '').trim();
        const looksUnrun = (isNaN(totalIssues) ? true : totalIssues <= 0) && !actionItems;
        return hasPlannedTag || (isFutureOrToday && looksUnrun);
    }
    catch (e) {
        return false;
    }
}
function meetingDateToInput_(dateValue) {
    try {
        // Prefer Utilities.formatDate wrapper to respect script/config timezone.
        return (typeof formatDate === 'function') ? formatDate(dateValue, 'yyyy-MM-dd') : '';
    }
    catch (e) {
        try {
            const d = dateValue instanceof Date ? dateValue : new Date(dateValue);
            if (isNaN(d.getTime()))
                return '';
            const yyyy = d.getFullYear();
            const mm = String(d.getMonth() + 1).padStart(2, '0');
            const dd = String(d.getDate()).padStart(2, '0');
            return `${yyyy}-${mm}-${dd}`;
        }
        catch (e2) {
            return '';
        }
    }
}
function meetingDateToDisplay_(dateValue) {
    try {
        return (typeof formatDate === 'function') ? formatDate(dateValue, 'long') : String(dateValue || '');
    }
    catch (e) {
        return String(dateValue || '');
    }
}
function parseAttendees_(value) {
    try {
        if (!value)
            return [];
        if (Array.isArray(value))
            return value.map(v => String(v)).map(s => s.trim()).filter(Boolean);
        return String(value)
            .split(',')
            .map(s => s.trim())
            .filter(Boolean);
    }
    catch (e) {
        return [];
    }
}
function getPlannedMeetings_(plant, limit = 25) {
    try {
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const sheet = (typeof getMeetingLogSheet === 'function') ? getMeetingLogSheet() : null;
        if (!sheet)
            return [];
        const data = sheet.getDataRange().getValues();
        if (!data || data.length < 2)
            return [];
        const out = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const meeting = (typeof rowToMeeting === 'function') ? rowToMeeting(row) : null;
            if (!meeting || !meeting.meetingId)
                continue;
            if (plant && meeting.plant !== plant)
                continue;
            if (!isPlannedMeetingRecord_(meeting))
                continue;
            out.push({
                meetingId: String(meeting.meetingId || ''),
                planned: true,
                plant: String(meeting.plant || ''),
                meetingType: String(meeting.meetingType || ''),
                meetingDateInput: meetingDateToInput_(meeting.meetingDate),
                meetingDateDisplay: meetingDateToDisplay_(meeting.meetingDate),
                attendees: parseAttendees_(meeting.attendees),
                agendaTopics: String(meeting.agendaTopics || ''),
                safetyMoment: String(meeting.safetyMoment || ''),
                createdBy: String(meeting.createdBy || ''),
                createdDate: meetingDateToDisplay_(meeting.createdDate),
                _sort: String(meetingDateToInput_(meeting.meetingDate) || '') + '|' + String(meeting.meetingId || '')
            });
        }
        out.sort((a, b) => String(a._sort).localeCompare(String(b._sort)));
        return out.slice(0, limit).map(m => {
            // strip private sort key
            const { _sort, ...rest } = m;
            return rest;
        });
    }
    catch (e) {
        return [];
    }
}
/**
 * Default category types (used as a safe fallback when CONFIG fails to load).
 * Includes both legacy issue categories and ROCC equipment taxonomy categories.
 */
const DEFAULT_EQUIPMENT_CATEGORIES = [
    // Legacy categories
    'Instrumentation',
    'Equipment',
    'Valve',
    'Process',
    'Quality',
    'Communication',
    'Maintenance',
    'Upset/Shutdown',
    'Controls',
    'TAR/Outage',
    'Optimization',
    // Equipment taxonomy categories
    'Auxiliary Systems',
    'Cryogenic Systems',
    'Rotating Equipment',
    'Safety Systems',
    'Stationary Equipment'
];
/**
 * Default meeting type options (mirrors CONFIG.MEETING_TYPES).
 */
const DEFAULT_MEETING_TYPES = [
    { code: 'BW', name: 'Biweekly Meeting', description: 'Regular biweekly process engineering meeting' },
    { code: 'EM', name: 'Emergency', description: 'Emergency response meeting' },
    { code: 'TR', name: 'Training', description: 'Training session' },
    { code: 'QR', name: 'Quality Review', description: 'Quality review meeting' }
];
/**
 * Default attendee roles (mirrors CONFIG.ATTENDEE_ROLES).
 */
const DEFAULT_ATTENDEE_ROLES = [
    'Process Engineer',
    'Lead Operator',
    'Maintenance Supervisor',
    'Plant Manager',
    'Zone Engineer',
    'Controls Engineer',
    'Safety Representative',
    'Quality Engineer',
    'ROCC Representative',
    'AFF Engineer'
];
/**
 * Remove existing VALUE_IN_LIST / VALUE_IN_RANGE validations from a sheet (keeps other validations).
 * This is used to satisfy the "remove all dropdowns" requirement even if older versions applied them.
 */
function clearListDropdownValidations_(sheet, expectedMinColumns = 1) {
    try {
        if (!sheet)
            return;
        const maxRows = sheet.getMaxRows();
        if (maxRows < 2)
            return;
        const maxCols = Math.max(sheet.getLastColumn(), expectedMinColumns);
        if (maxCols < 1)
            return;
        const sampleRows = Math.min(50, Math.max(1, maxRows - 1));
        const dvMatrix = sheet.getRange(2, 1, sampleRows, maxCols).getDataValidations();
        if (!dvMatrix || dvMatrix.length === 0)
            return;
        const listCols = [];
        for (let c = 0; c < maxCols; c++) {
            let hasList = false;
            for (let r = 0; r < dvMatrix.length; r++) {
                const dv = dvMatrix[r] ? dvMatrix[r][c] : null;
                if (!dv)
                    continue;
                const t = dv.getCriteriaType();
                if (t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST ||
                    t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
                    hasList = true;
                    break;
                }
            }
            if (hasList)
                listCols.push(c + 1); // 1-indexed
        }
        if (listCols.length === 0)
            return;
        for (const col of listCols) {
            sheet.getRange(2, col, maxRows - 1, 1).clearDataValidations();
        }
    }
    catch (e) {
        // Never block core flows on cleanup.
    }
}
/**
 * Ensure Meeting Log exists and has the expanded Option B schema.
 * This is also called defensively by `DataAccess.createMeeting/updateMeeting`.
 */
// Cache flag to skip expensive schema check after first verification per script execution
let meetingLogSchemaVerified_ = false;

function ensureMeetingLogSchema_() {
    // Fast path: if we've already verified this execution, skip the check
    if (meetingLogSchemaVerified_) return;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = (typeof CONFIG !== 'undefined' && CONFIG.SHEET_NAMES && CONFIG.SHEET_NAMES.MEETING_LOG) ? CONFIG.SHEET_NAMES.MEETING_LOG : 'Meeting Log';
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        sheet.getRange(1, 1, 1, HEADERS.MEETING_LOG.length).setValues([HEADERS.MEETING_LOG]);
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, HEADERS.MEETING_LOG.length).setFontWeight('bold');
        clearListDropdownValidations_(sheet, HEADERS.MEETING_LOG.length);
        // Flush after creating new sheet to ensure subsequent reads see it
        SpreadsheetApp.flush();
        meetingLogSchemaVerified_ = true;
        return;
    }
    const expectedHeaders = (HEADERS && HEADERS.MEETING_LOG) ? HEADERS.MEETING_LOG : [];
    const expectedLen = expectedHeaders.length;
    // Ensure the sheet has enough columns for the canonical schema.
    const maxCols = sheet.getMaxColumns();
    if (maxCols < expectedLen) {
        sheet.insertColumnsAfter(maxCols, expectedLen - maxCols);
    }
    const existingLastCol = Math.max(sheet.getLastColumn(), expectedLen);
    // Raw values are faster than display values and sufficient for header matching.
    const existingHeaders = sheet.getRange(1, 1, 1, existingLastCol).getValues()[0] || [];
    const norm = (v) => String(v || '').trim();
    const headersMatch = () => {
        for (let i = 0; i < expectedLen; i++) {
            if (norm(existingHeaders[i]) !== norm(expectedHeaders[i]))
                return false;
        }
        return true;
    };
    // If headers already match, nothing to do (aside from ensuring any missing cols are present).
    if (headersMatch()) {
        let needsFlush = false;
        if (sheet.getLastColumn() < expectedLen) {
            sheet.getRange(1, 1, 1, expectedLen).setValues([expectedHeaders]);
            needsFlush = true;
        }
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, expectedLen).setFontWeight('bold');
        if (needsFlush) {
            SpreadsheetApp.flush();
        }
        meetingLogSchemaVerified_ = true;
        return;
    }
    // Schema migration: reorder columns based on header names so meeting CRUD reads/writes correctly.
    // This preserves existing data as best-effort, and also renames "Prev Meeting *" → "Previous Meeting *".
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
        sheet.getRange(1, 1, 1, expectedLen).setValues([expectedHeaders]);
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, expectedLen).setFontWeight('bold');
        clearListDropdownValidations_(sheet, expectedLen);
        // Flush after header setup to ensure subsequent reads see the correct structure
        SpreadsheetApp.flush();
        meetingLogSchemaVerified_ = true;
        return;
    }
    const oldValues = sheet.getRange(1, 1, lastRow, existingLastCol).getValues();
    const oldHeadersRaw = oldValues[0] || [];
    const oldHeaderToIndex = new Map();
    for (let c = 0; c < oldHeadersRaw.length; c++) {
        const key = norm(oldHeadersRaw[c]);
        if (key && !oldHeaderToIndex.has(key))
            oldHeaderToIndex.set(key, c);
    }
    const getOld = (row, headerCandidates) => {
        for (const name of headerCandidates) {
            const idx = oldHeaderToIndex.get(norm(name));
            if (idx !== undefined)
                return row[idx];
        }
        return '';
    };
    const headerCandidatesFor = (newHeader) => {
        const h = norm(newHeader);
        if (h === 'Previous Meeting ID')
            return ['Previous Meeting ID', 'Prev Meeting ID'];
        if (h === 'Previous Meeting Summary')
            return ['Previous Meeting Summary', 'Prev Meeting Summary'];
        if (h === 'Outage/TAR Planning')
            return ['Outage/TAR Planning', 'Outage / TAR Planning', 'TAR/Outage Planning', 'TAR Planning'];
        if (h === 'Prev Meeting Summary')
            return ['Prev Meeting Summary', 'Previous Meeting Summary'];
        // Everything else uses the same header name.
        return [newHeader];
    };
    const newValues = new Array(lastRow);
    newValues[0] = expectedHeaders.slice();
    for (let r = 1; r < lastRow; r++) {
        const oldRow = oldValues[r] || [];
        const newRow = new Array(expectedLen).fill('');
        for (let c = 0; c < expectedLen; c++) {
            const h = expectedHeaders[c];
            // Note: "Safety Moment" appears twice in the canonical header list; both map to the same old value.
            newRow[c] = getOld(oldRow, headerCandidatesFor(h));
        }
        newValues[r] = newRow;
    }
    sheet.getRange(1, 1, lastRow, expectedLen).setValues(newValues);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, expectedLen).setFontWeight('bold');
    clearListDropdownValidations_(sheet, expectedLen);
    // Flush changes to ensure subsequent reads see the migrated data
    SpreadsheetApp.flush();
    meetingLogSchemaVerified_ = true;
    logMessage('INFO', 'Meeting Log schema migrated to canonical header order');
}
/**
 * Include HTML file content for templating (used by MeetingForm.html)
 * @param {string} filename - File name without extension (e.g. 'MeetingStyles')
 * @return {string} File contents
 */
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
/**
 * Show meeting error to user (mirrors showROCCBridgeError_ pattern)
 * @param {string} title - Dialog title
 * @param {string} message - Error message
 */
function showMeetingError_(title, message) {
    try {
        SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    catch (e) {
        Logger.log('Meeting Error: ' + title + ' — ' + message);
    }
}
function showMeetingForm() {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        SpreadsheetApp.getUi().alert('Meeting tracking is not enabled');
        return;
    }
    try {
        ensureMeetingLogSchema_();
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    // Always start a NEW meeting by default (do not auto-resume prior sessions)
    try {
        clearMeetingSessionOnly_();
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    // Use template to bootstrap config into the HTML (avoids client-side "load config" hangs)
    const template = HtmlService.createTemplateFromFile('phase-2-enterprise/MeetingForm');
    try {
        template.bootstrapConfig = (typeof getMeetingFormConfigClient_ === 'function') ? getMeetingFormConfigClient_() : null;
    }
    catch (e) {
        template.bootstrapConfig = null;
    }
    // Default (normal flow) - only set by the planned meeting shortcut when needed.
    template.autoOpenPlannedMeetingId = '';
    const html = template.evaluate()
        .setWidth(2400)
        .setHeight(1400);
    SpreadsheetApp.getUi().showModelessDialog(html, '📅 Meeting Entry - ASU Tracker');
}
function getMeetingFormConfig() {
    // Absolute minimum fallback - must never throw and must never return empty required option lists.
    const fallbackPlants = (typeof ALL_PLANTS !== 'undefined' && Array.isArray(ALL_PLANTS) && ALL_PLANTS.length > 0)
        ? ALL_PLANTS.slice()
        : ['Bozrah', 'Chicago Heights', 'Jefferson', 'Denver'];
    let currentUser = '';
    try {
        currentUser = (Session.getActiveUser().getEmail && Session.getActiveUser().getEmail()) || '';
    }
    catch (e) {
        currentUser = '';
    }
    const fallback = {
        plants: fallbackPlants,
        categories: DEFAULT_EQUIPMENT_CATEGORIES.slice(),
        impacts: ['None', 'Minor', 'Major', 'Critical'],
        risks: ['Low', 'Medium', 'High', 'Critical'],
        meetingTypes: DEFAULT_MEETING_TYPES.slice(),
        attendeeRoles: DEFAULT_ATTENDEE_ROLES.slice(),
        pilotPlant: 'Bozrah',
        currentUser: currentUser
    };
    try {
        let plants = [];
        try {
            plants = (typeof getActivePlantNames === 'function') ? getActivePlantNames() : [];
        }
        catch (e) {
            plants = [];
        }
        // Ensure plants never comes back empty (prevents blank dropdowns if config is misloaded).
        if (!Array.isArray(plants) || plants.length === 0) {
            try {
                if (typeof ALL_PLANTS !== 'undefined' && Array.isArray(ALL_PLANTS) && ALL_PLANTS.length > 0) {
                    plants = ALL_PLANTS.slice();
                }
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        }
        if (!Array.isArray(plants) || plants.length === 0) {
            try {
                // Fall back to CONFIG.PLANTS object if available
                const cfgPlants = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.PLANTS) ? CONFIG.PLANTS : null;
                if (cfgPlants && typeof cfgPlants === 'object') {
                    const names = Object.values(cfgPlants)
                        .map((p) => (p && p.name) ? String(p.name) : '')
                        .filter((n) => n && n.trim());
                    if (names.length > 0)
                        plants = Array.from(new Set(names)).sort();
                }
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        }
        if (!Array.isArray(plants) || plants.length === 0) {
            plants = fallback.plants;
        }
        let categories = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.CATEGORIES)) ? CONFIG.CATEGORIES : fallback.categories;
        if (!Array.isArray(categories) || categories.length === 0)
            categories = fallback.categories;
        // Prefer explicit option arrays from Config (avoids Object.keys on arrays/objects).
        const impacts = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.PRODUCTION_IMPACTS) && CONFIG.PRODUCTION_IMPACTS.length > 0)
            ? CONFIG.PRODUCTION_IMPACTS
            : fallback.impacts;
        const risks = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.PRODUCTION_RISK) && CONFIG.PRODUCTION_RISK.length > 0)
            ? CONFIG.PRODUCTION_RISK
            : fallback.risks;
        const responsibilityTypes = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.RESPONSIBILITY_TYPES) && CONFIG.RESPONSIBILITY_TYPES.length > 0)
            ? CONFIG.RESPONSIBILITY_TYPES
            : (typeof VALIDATION !== 'undefined' && VALIDATION && VALIDATION.DROPDOWNS && Array.isArray(VALIDATION.DROPDOWNS.RESPONSIBILITY_TYPE))
                ? VALIDATION.DROPDOWNS.RESPONSIBILITY_TYPE
                : ['ROCC', 'SIO Process Engineer', 'Zone Engineer', 'AFF', 'Controls', 'Maintenance/Reliability'];
        const roccRequestTypes = (typeof VALIDATION !== 'undefined' && VALIDATION && VALIDATION.DROPDOWNS && Array.isArray(VALIDATION.DROPDOWNS.ROCC_REQUEST_TYPE))
            ? VALIDATION.DROPDOWNS.ROCC_REQUEST_TYPE
            : ['Technical Support', 'Resource Allocation', 'Priority Decision', 'Escalation', 'Other'];
        const woRequiredOptions = (typeof VALIDATION !== 'undefined' && VALIDATION && VALIDATION.DROPDOWNS && Array.isArray(VALIDATION.DROPDOWNS.WO_REQUIRED))
            ? VALIDATION.DROPDOWNS.WO_REQUIRED
            : ['No', 'Yes - Will Create', 'Yes - Exists'];
        const mocRequiredOptions = (typeof VALIDATION !== 'undefined' && VALIDATION && VALIDATION.DROPDOWNS && Array.isArray(VALIDATION.DROPDOWNS.MOC_REQUIRED))
            ? VALIDATION.DROPDOWNS.MOC_REQUIRED
            : ['No', 'Yes', 'TBD'];
        const meetingTypes = (() => {
            try {
                const list = getMeetingTypeOptions();
                if (Array.isArray(list) && list.length > 0)
                    return list;
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
            return fallback.meetingTypes;
        })();
        const attendeeRoles = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.ATTENDEE_ROLES) && CONFIG.ATTENDEE_ROLES.length > 0)
            ? CONFIG.ATTENDEE_ROLES
            : fallback.attendeeRoles;
        const pilotPlant = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.DEPLOYMENT && CONFIG.DEPLOYMENT.PILOT_PLANT)
            ? CONFIG.DEPLOYMENT.PILOT_PLANT
            : fallback.pilotPlant;
        const subCategories = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SUB_CATEGORIES && typeof CONFIG.SUB_CATEGORIES === 'object')
            ? CONFIG.SUB_CATEGORIES
            : {};
        return {
            plants,
            categories,
            subCategories,
            impacts,
            risks,
            responsibilityTypes,
            roccRequestTypes,
            woRequiredOptions,
            mocRequiredOptions,
            meetingTypes: meetingTypes,
            attendeeRoles: attendeeRoles,
            pilotPlant: pilotPlant,
            currentUser: fallback.currentUser,
            safetyMoment: (typeof getWeeklySafetyMoment === 'function') ? getWeeklySafetyMoment() : null
        };
    }
    catch (e) {
        return fallback;
    }
}
/**
 * Client-safe Meeting config endpoint.
 * Returns only JSON-serializable primitives/arrays so HtmlService + google.script.run
 * cannot drop the payload due to non-serializable values.
 */
function getMeetingFormConfigClient_() {
    try {
        const cfg = (typeof getMeetingFormConfig === 'function') ? getMeetingFormConfig() : {};
        const safeArr = (v) => (Array.isArray(v) ? v : []);
        const safeStr = (v) => (v === null || v === undefined) ? '' : String(v);
        const safeObj = (v) => (v && typeof v === 'object' ? v : {});
        const pilotPlant = safeStr(cfg.pilotPlant);
        // Pre-fetch pilot plant meeting data to avoid client-side RPC delay on first load
        let pilotPlantData = null;
        try {
            if (pilotPlant && typeof getPlantMeetingData === 'function') {
                pilotPlantData = getPlantMeetingData(pilotPlant, { includeOpenIssues: false });
            }
        } catch (e) {
            // Non-fatal - client will fetch if needed
        }
        const out = {
            plants: safeArr(cfg.plants),
            categories: safeArr(cfg.categories),
            subCategories: safeObj(cfg.subCategories),
            meetingTypes: safeArr(cfg.meetingTypes),
            attendeeRoles: safeArr(cfg.attendeeRoles),
            pilotPlant: pilotPlant,
            impacts: safeArr(cfg.impacts),
            risks: safeArr(cfg.risks),
            responsibilityTypes: safeArr(cfg.responsibilityTypes),
            roccRequestTypes: safeArr(cfg.roccRequestTypes),
            woRequiredOptions: safeArr(cfg.woRequiredOptions),
            mocRequiredOptions: safeArr(cfg.mocRequiredOptions),
            // Optional fields (safe primitives only)
            currentUser: safeStr(cfg.currentUser || ''),
            safetyMoment: cfg.safetyMoment ? {
                category: safeStr(cfg.safetyMoment.category || ''),
                title: safeStr(cfg.safetyMoment.title || ''),
                content: safeStr(cfg.safetyMoment.content || ''),
                keyPoints: safeArr(cfg.safetyMoment.keyPoints).map((x) => safeStr(x))
            } : null,
            // Pre-loaded plant data (if available) - keyed by plant name
            preloadedPlantData: pilotPlantData ? { [pilotPlant]: pilotPlantData } : {}
        };
        // Force JSON-safe deep clone (drops non-serializable values safely).
        return JSON.parse(JSON.stringify(out));
    }
    catch (e) {
        // Last-resort minimal fallback (must be JSON-safe)
        return {
            plants: ['Bozrah', 'Chicago Heights', 'Jefferson', 'Denver'],
            categories: DEFAULT_EQUIPMENT_CATEGORIES.slice(),
            meetingTypes: DEFAULT_MEETING_TYPES.slice(),
            attendeeRoles: DEFAULT_ATTENDEE_ROLES.slice(),
            pilotPlant: 'Bozrah',
            impacts: ['None', 'Minor', 'Major', 'Critical'],
            risks: ['Low', 'Medium', 'High', 'Critical'],
            responsibilityTypes: ['ROCC', 'SIO Process Engineer', 'Zone Engineer', 'AFF', 'Controls', 'Maintenance/Reliability'],
            roccRequestTypes: ['Technical Support', 'Resource Allocation', 'Priority Decision', 'Escalation', 'Other'],
            woRequiredOptions: ['No', 'Yes - Will Create', 'Yes - Exists'],
            mocRequiredOptions: ['No', 'Yes', 'TBD'],
            currentUser: '',
            safetyMoment: null
        };
    }
}
/**
 * Create a meeting record in advance (planned meeting).
 * Does NOT start a meeting session; it only creates the Meeting Log row.
 */
function planMeetingSession(sessionData) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        const plant = sessionData && sessionData.plant ? String(sessionData.plant) : '';
        const meetingType = sessionData && sessionData.meetingType ? String(sessionData.meetingType) : '';
        const meetingDate = (sessionData && sessionData.meetingDate)
            ? ((typeof parseDateInputLocal === 'function')
                ? (parseDateInputLocal(sessionData.meetingDate, false) || new Date())
                : new Date(sessionData.meetingDate))
            : new Date();
        const attendees = sessionData && sessionData.attendees ? sessionData.attendees : [];
        const agendaTopics = sessionData && sessionData.agendaTopics ? String(sessionData.agendaTopics) : '';
        const safetyMoment = sessionData && sessionData.safetyMoment ? String(sessionData.safetyMoment) : '';
        let user = '';
        try {
            user = (Session.getActiveUser().getEmail && Session.getActiveUser().getEmail()) || '';
        }
        catch (e) {
            user = '';
        }
        const createdAt = (typeof formatDate === 'function') ? formatDate(new Date(), 'datetime') : String(new Date());
        const plannedNote = `${PLANNED_MEETING_NOTE_PREFIX} Created in advance by ${user || 'Unknown'} on ${createdAt}`;
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const created = createMeeting({
            plant,
            meetingType,
            meetingDate,
            attendees,
            noAttendees: false,
            agendaTopics,
            safetyMoment,
            notes: plannedNote,
            planned: true
        });
        if (!created || !created.success) {
            const err = (created && created.error) ? created.error :
                (created && created.errors && Array.isArray(created.errors)) ? created.errors.join('\n') :
                    'Failed to create planned meeting';
            return { success: false, error: err };
        }
        const meetingId = String(created.meetingId || '');
        return {
            success: true,
            meetingId,
            plannedMeeting: {
                meetingId,
                plant,
                meetingType,
                meetingDateInput: meetingDateToInput_(meetingDate),
                meetingDateDisplay: meetingDateToDisplay_(meetingDate),
                attendees: parseAttendees_(attendees),
                agendaTopics,
                safetyMoment
            }
        };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * List planned meetings (client-safe).
 */
function getPlannedMeetingsClient_(plant) {
    try {
        const list = getPlannedMeetings_(plant, 50) || [];
        return JSON.parse(JSON.stringify(list));
    }
    catch (e) {
        return [];
    }
}
/**
 * Open an existing planned meeting (sets CURRENT_MEETING_ID for the user and returns meeting + open issues).
 */
function openPlannedMeetingSession(meetingId) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        const id = meetingId ? String(meetingId).trim() : '';
        if (!id)
            return { success: false, error: 'Missing meetingId' };
        const meeting = (typeof getMeeting === 'function') ? getMeeting(id) : null;
        if (!meeting)
            return { success: false, error: 'Planned meeting not found' };
        const planned = isPlannedMeetingRecord_(meeting);
        const props = PropertiesService.getUserProperties();
        props.setProperty('CURRENT_MEETING_ID', id);
        props.setProperty('CURRENT_MEETING_PLANT', meeting.plant || '');
        // For speed, allow callers to defer loading open issues (e.g., show UI first, load list in background).
        const args = Array.prototype.slice.call(arguments, 0);
        const options = (args && args.length >= 2) ? args[1] : null;
        const includeOpenIssues = !(options && typeof options === 'object' && options.includeOpenIssues === false);
        const plantData = includeOpenIssues ? (getPlantMeetingData(meeting.plant) || {}) : {};
        // If this meeting record doesn't have TAR/Outage stored yet, carry over from the last active plan for the plant.
        let outageTarPlanning = '';
        try {
            outageTarPlanning = String(meeting.outageTarPlanning || '');
            if (!outageTarPlanning || !outageTarPlanning.trim()) {
                outageTarPlanning = getCarryoverOutageTarPlanningForPlant_(String(meeting && meeting.plant ? meeting.plant : '')) || '';
            }
        }
        catch (e) {
            outageTarPlanning = '';
        }
        return {
            success: true,
            meetingId: id,
            meeting: {
                meetingId: id,
                planned,
                plant: String(meeting.plant || ''),
                meetingType: String(meeting.meetingType || ''),
                meetingDate: meetingDateToInput_(meeting.meetingDate),
                attendees: parseAttendees_(meeting.attendees),
                agendaTopics: String(meeting.agendaTopics || ''),
                safetyMoment: String(meeting.safetyMoment || ''),
                // Draft fields (so planned meetings can be edited incrementally before the meeting occurs)
                notes: String(meeting.notes || ''),
                outageTarPlanning: String(outageTarPlanning || '')
            },
            openIssues: plantData.openIssues || []
        };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Update a meeting draft (lightweight client endpoint).
 * Used to persist Notes and/or Outage/TAR Planning while a meeting is planned/in-progress.
 */
function updateMeetingDraftClient_(meetingId, updates) {
    try {
        const id = meetingId ? String(meetingId).trim() : '';
        if (!id)
            return { success: false, error: 'Missing meetingId' };
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const meeting = (typeof getMeeting === 'function') ? getMeeting(id) : null;
        if (!meeting)
            return { success: false, error: 'Meeting not found' };
        // Allow draft updates for planned meetings or meetings scheduled for today/future.
        let allow = false;
        try {
            const planned = isPlannedMeetingRecord_(meeting);
            const d = meeting.meetingDate instanceof Date ? meeting.meetingDate : new Date(meeting.meetingDate);
            const validDate = d instanceof Date && !isNaN(d.getTime());
            const today = new Date();
            today.setHours(0, 0, 0, 0);
            const isTodayOrFuture = validDate ? d.getTime() >= today.getTime() : false;
            allow = planned || isTodayOrFuture;
        }
        catch (e) {
            allow = true;
        }
        if (!allow) {
            return { success: false, error: 'This meeting is in the past and draft edits are locked.' };
        }
        const safe = {};
        if (updates && Object.prototype.hasOwnProperty.call(updates, 'notes')) {
            safe.notes = String(updates.notes || '');
        }
        if (updates && Object.prototype.hasOwnProperty.call(updates, 'outageTarPlanning')) {
            safe.outageTarPlanning = String(updates.outageTarPlanning || '');
        }
        if (Object.keys(safe).length === 0)
            return { success: true, meetingId: id };
        // Delegate write to shared DataAccess.updateMeeting (handles schema + lastModified).
        const res = (typeof updateMeeting === 'function') ? updateMeeting(id, safe) : { success: true, meetingId: id };
        return (res && typeof res === 'object') ? res : { success: true, meetingId: id };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Update an existing planned meeting's metadata (date/type/attendees/agenda/safety).
 * This does NOT create any action items; it only updates the Meeting Log row.
 *
 * Note:
 * - We keep the Meeting ID stable (meetingId does NOT change), even if meetingDate/type changes.
 * - We only allow updates for meetings still marked as planned via Notes prefix "[PLANNED]".
 */
function updatePlannedMeetingSession(meetingId, updates) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        const id = meetingId ? String(meetingId).trim() : '';
        if (!id)
            return { success: false, error: 'Missing meetingId' };
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const sheet = (typeof getMeetingLogSheet === 'function') ? getMeetingLogSheet() : null;
        if (!sheet)
            return { success: false, error: 'Meeting Log sheet not found' };
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return { success: false, error: 'Meeting Log has no data rows' };
        const data = sheet.getRange(2, 1, lastRow - 1, Math.max(1, sheet.getLastColumn())).getValues();
        let rowIndex = -1;
        let row = null;
        for (let i = 0; i < data.length; i++) {
            const r = data[i] || [];
            if (String(r[SCHEMA.MEETING_LOG.MEETING_ID] || '').trim() === id) {
                rowIndex = i + 2; // offset header
                row = r;
                break;
            }
        }
        if (!row || rowIndex < 2)
            return { success: false, error: 'Planned meeting not found' };
        const existingNotesRaw = row[SCHEMA.MEETING_LOG.NOTES] ? String(row[SCHEMA.MEETING_LOG.NOTES]) : '';
        const existingNotes = existingNotesRaw.trim();
        // Planned detection is forgiving: allow older/edited notes and also "future with no issues yet".
        const existingMeeting = (typeof rowToMeeting === 'function') ? rowToMeeting(row) : null;
        const planned = isPlannedMeetingRecord_(existingMeeting || { notes: existingNotesRaw });
        if (!planned) {
            return { success: false, error: 'This meeting is not recognized as a planned/future meeting (no [PLANNED] tag and it does not look unstarted).' };
        }
        // Ensure Notes begins with [PLANNED] so it will show in the planned-meeting list.
        if (existingNotes.indexOf(PLANNED_MEETING_NOTE_PREFIX) !== 0) {
            let user = '';
            try {
                user = (Session.getActiveUser().getEmail && Session.getActiveUser().getEmail()) || '';
            }
            catch (e) {
                user = '';
            }
            const stamp = (typeof formatDate === 'function') ? formatDate(new Date(), 'datetime') : String(new Date());
            const prefixLine = `${PLANNED_MEETING_NOTE_PREFIX} Converted to planned meeting by ${user || 'Unknown'} on ${stamp}`;
            const merged = existingNotesRaw && existingNotesRaw.trim()
                ? (prefixLine + '\n\n' + existingNotesRaw)
                : prefixLine;
            sheet.getRange(rowIndex, SCHEMA.MEETING_LOG.NOTES + 1).setValue(merged);
        }
        // Normalize update payload (client sends ISO date strings and arrays).
        const meetingType = updates && updates.meetingType ? String(updates.meetingType).trim() : '';
        const meetingDate = (updates && updates.meetingDate)
            ? ((typeof parseDateInputLocal === 'function')
                ? (parseDateInputLocal(updates.meetingDate, false) || new Date(updates.meetingDate))
                : new Date(updates.meetingDate))
            : null;
        const attendees = updates && updates.attendees ? updates.attendees : null;
        const agendaTopics = updates && updates.agendaTopics !== undefined ? String(updates.agendaTopics) : null;
        const safetyMoment = updates && updates.safetyMoment !== undefined ? String(updates.safetyMoment) : null;
        const noAttendees = !!(updates && updates.noAttendees);
        // Batch updates into single setValues call for performance (reduces 7+ API calls to 1)
        const lastCol = sheet.getLastColumn();
        const currentRow = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

        // Apply updates to the row array
        if (meetingType) {
            currentRow[SCHEMA.MEETING_LOG.MEETING_TYPE] = meetingType;
        }
        if (meetingDate && !isNaN(meetingDate.getTime())) {
            currentRow[SCHEMA.MEETING_LOG.MEETING_DATE] = meetingDate;
        }
        if (attendees !== null) {
            const arr = Array.isArray(attendees) ? attendees : parseAttendees_(attendees);
            currentRow[SCHEMA.MEETING_LOG.ATTENDEES] = arr.join(', ');
        }
        if (agendaTopics !== null) {
            currentRow[SCHEMA.MEETING_LOG.AGENDA_TOPICS] = agendaTopics;
        }
        if (safetyMoment !== null) {
            currentRow[SCHEMA.MEETING_LOG.SAFETY_MOMENT] = safetyMoment;
        }
        currentRow[SCHEMA.MEETING_LOG.NO_ATTENDEES] = noAttendees ? 'Yes' : '';
        currentRow[SCHEMA.MEETING_LOG.LAST_MODIFIED] = new Date();

        // Single write operation
        sheet.getRange(rowIndex, 1, 1, lastCol).setValues([currentRow]);
        // Return updated meeting (reuse read helper)
        const meeting = (typeof getMeeting === 'function') ? getMeeting(id) : null;
        if (!meeting)
            return { success: false, error: 'Update applied, but failed to re-read meeting record' };
        // Refresh CURRENT_MEETING_PLANT for this user (safe even if unchanged)
        try {
            const props = PropertiesService.getUserProperties();
            props.setProperty('CURRENT_MEETING_ID', id);
            props.setProperty('CURRENT_MEETING_PLANT', meeting.plant || '');
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        return {
            success: true,
            meetingId: id,
            meeting: {
                meetingId: id,
                planned: true,
                plant: String(meeting.plant || ''),
                meetingType: String(meeting.meetingType || ''),
                meetingDate: meetingDateToInput_(meeting.meetingDate),
                attendees: parseAttendees_(meeting.attendees),
                agendaTopics: String(meeting.agendaTopics || ''),
                safetyMoment: String(meeting.safetyMoment || '')
            }
        };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}

/**
 * Update an existing action item from the meeting form
 * This actually updates the item in the Zone Tracker instead of creating a new one
 * @param {string} actionId - The action ID to update
 * @param {Object} updates - The fields to update
 * @return {Object} Result with success status
 */
function updateExistingActionItem(actionId, updates) {
    try {
        if (!actionId) {
            return { success: false, error: 'No action ID provided' };
        }

        // Extract zone from action ID or updates
        let zone = '';
        if (updates && updates.plant) {
            zone = typeof getZoneFromPlant === 'function' ? getZoneFromPlant(updates.plant) : '';
        }
        if (!zone && actionId) {
            // Try to determine zone from action ID prefix (e.g., DENV -> Denver -> West)
            const plantPrefixes = (typeof CONFIG !== 'undefined' && CONFIG.PLANT_PREFIXES) ? CONFIG.PLANT_PREFIXES : {};
            const prefix = actionId.split('-')[0];
            const plant = plantPrefixes[prefix];
            if (plant && typeof getZoneFromPlant === 'function') {
                zone = getZoneFromPlant(plant);
            }
        }

        // Build entry data for update
        const entryData = {
            actionId: actionId,
            systemTag: updates.systemTag,
            category: updates.category,
            subCategory: updates.subCategory,
            issueDescription: updates.description || updates.issueDescription,
            immediateAction: updates.immediateAction,
            correctiveAction: updates.correctiveAction || updates.recommendedAction,
            responsible: updates.responsible,
            priority: updates.priority,
            status: updates.status,
            targetDate: updates.targetDate,
            productionImpact: updates.productionImpact,
            productionRisk: updates.productionRisk,
            roccSupport: updates.roccSupport,
            woNumber: updates.workOrderNumber || updates.woNumber,
            mocSapNumber: updates.mocNumber || updates.mocSapNumber,
            notes: updates.notes || updates.remarks
        };

        // Call the update function
        if (typeof updateZoneEntry === 'function') {
            const result = updateZoneEntry(actionId, entryData, zone);

            // If ROCC Support is Yes, sync to ROCC instantly
            if (result.success && updates.roccSupport === 'Yes') {
                try {
                    if (typeof updateROCCItemFromPlantTracker === 'function') {
                        updateROCCItemFromPlantTracker(actionId, entryData);
                    }
                } catch (roccErr) {
                    Logger.log('ROCC sync error (non-blocking): ' + roccErr.toString());
                }
            }

            return result;
        } else {
            return { success: false, error: 'updateZoneEntry function not available' };
        }
    } catch (e) {
        Logger.log('updateExistingActionItem error: ' + e.toString());
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}

/**
 * Show a small picker dialog listing planned meetings, then open the selected one.
 * Menu shortcut entry point.
 */
function showPlannedMeetingPicker() {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        SpreadsheetApp.getUi().alert('Meeting tracking is not enabled');
        return;
    }
    try {
        const template = HtmlService.createTemplateFromFile('phase-2-enterprise/PlannedMeetingPicker');
        let list = [];
        try {
            list = (typeof getPlannedMeetingsClient_ === 'function') ? (getPlannedMeetingsClient_() || []) : [];
        }
        catch (e) {
            list = [];
        }
        try {
            template.plannedMeetingsJson = JSON.stringify(list || []);
        }
        catch (e) {
            template.plannedMeetingsJson = '[]';
        }
        const html = template.evaluate()
            .setWidth(560)
            .setHeight(340);
        // Use modeless so we can reliably open the Meeting Entry modeless dialog from the picker.
        SpreadsheetApp.getUi().showModelessDialog(html, '🗓️ Open Planned Meeting');
    }
    catch (e) {
        SpreadsheetApp.getUi().alert('Open Planned Meeting', String(e && e.message ? e.message : e), SpreadsheetApp.getUi().ButtonSet.OK);
    }
}
/**
 * Menu shortcut: open the Meeting Entry dialog in "planned meeting picker" mode.
 * This avoids the dialog-in-dialog deadlock by using a single dialog and showing an in-form selector.
 */
function showOpenPlannedMeetingForm() {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        SpreadsheetApp.getUi().alert('Meeting tracking is not enabled');
        return;
    }
    try {
        ensureMeetingLogSchema_();
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    try {
        clearMeetingSessionOnly_();
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    const template = HtmlService.createTemplateFromFile('phase-2-enterprise/MeetingForm');
    try {
        template.bootstrapConfig = (typeof getMeetingFormConfigClient_ === 'function') ? getMeetingFormConfigClient_() : null;
    }
    catch (e) {
        template.bootstrapConfig = null;
    }
    // Special sentinel value: MeetingForm will show a planned-meeting selector overlay.
    template.autoOpenPlannedMeetingId = '__SELECT__';
    const html = template.evaluate()
        .setWidth(2400)
        .setHeight(1400);
    SpreadsheetApp.getUi().showModelessDialog(html, '🗓️ Open Planned Meeting - ASU Tracker');
}
/**
 * Open the Meeting form and auto-load a planned meeting into the meeting interface.
 * Called from the planned meeting picker dialog.
 */
function showMeetingFormForPlannedMeeting_(meetingId) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        try {
            SpreadsheetApp.getActiveSpreadsheet().toast('Opening planned meeting ' + String(meetingId || '') + '…', 'ASU Tracker', 5);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            clearMeetingSessionOnly_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // If we are being called from within another dialog, the UI may block opening a new dialog
        // until the current one closes. A short sleep helps avoid deadlocks where the picker waits
        // for this call to return while the new dialog can't open yet.
        try {
            Utilities.sleep(250);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const template = HtmlService.createTemplateFromFile('phase-2-enterprise/MeetingForm');
        try {
            template.bootstrapConfig = (typeof getMeetingFormConfigClient_ === 'function') ? getMeetingFormConfigClient_() : null;
        }
        catch (e) {
            template.bootstrapConfig = null;
        }
        template.autoOpenPlannedMeetingId = meetingId ? String(meetingId) : '';
        const html = template.evaluate()
            .setWidth(2400)
            .setHeight(1400);
        SpreadsheetApp.getUi().showModelessDialog(html, '📅 Meeting Entry - ASU Tracker');
        return { success: true };
    }
    catch (e) {
        try {
            SpreadsheetApp.getActiveSpreadsheet().toast('Failed to open planned meeting: ' + String(e && e.message ? e.message : e), 'ASU Tracker', 10);
        }
        catch (e2) { Logger.log('WARN: MeetingManagement — ' + (e2 && e2.message || e2)); }
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Return the Meeting Entry HTML (as a string) with an auto-open planned meeting id.
 * Used by the planned meeting picker to replace itself with the Meeting UI (avoids dialog deadlocks).
 */
function getMeetingFormHtmlForPlannedMeeting_(meetingId) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const template = HtmlService.createTemplateFromFile('phase-2-enterprise/MeetingForm');
        try {
            template.bootstrapConfig = (typeof getMeetingFormConfigClient_ === 'function') ? getMeetingFormConfigClient_() : null;
        }
        catch (e) {
            template.bootstrapConfig = null;
        }
        template.autoOpenPlannedMeetingId = meetingId ? String(meetingId) : '';
        const htmlOut = template.evaluate();
        // HtmlOutput#getContent() returns the full HTML string
        const html = (htmlOut && htmlOut.getContent) ? htmlOut.getContent() : '';
        if (!html)
            return { success: false, error: 'Failed to render Meeting UI HTML' };
        return { success: true, html };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
function getMeetingTypeOptions() {
    const types = [];
    try {
        for (const code in (CONFIG && CONFIG.MEETING_TYPES ? CONFIG.MEETING_TYPES : {})) {
            types.push({
                code,
                name: CONFIG.MEETING_TYPES[code].name,
                description: CONFIG.MEETING_TYPES[code].description
            });
        }
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    return types;
}
/**
 * Preview Meeting ID without creating a record.
 * @param {string} plantName
 * @param {string} meetingType
 * @param {string} dateString - YYYY-MM-DD
 * @return {string}
 */
function previewMeetingID(plantName, meetingType, dateString) {
    try {
        const plantCode = (typeof getPlantCode === 'function') ? getPlantCode(plantName) : null;
        if (!plantCode)
            return '';
        const parsed = (typeof parseDateInputLocal === 'function')
            ? parseDateInputLocal(dateString, false)
            : (dateString ? new Date(dateString) : new Date());
        const d = parsed || new Date();
        if (isNaN(d.getTime()))
            return '';
        const yy = String(d.getFullYear()).slice(-2);
        const ddd = String((typeof getDayOfYear === 'function') ? getDayOfYear(d) : 1).padStart(3, '0');
        const type = String(meetingType || 'BW').trim().toUpperCase();
        return `${plantCode}-${type}${yy}${ddd}`;
    }
    catch (e) {
        return '';
    }
}
function getAllSafetyMoments() {
    try {
        if (typeof SAFETY_MOMENTS !== 'undefined' && Array.isArray(SAFETY_MOMENTS))
            return SAFETY_MOMENTS;
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    try {
        if (typeof CONFIG !== 'undefined' && Array.isArray(CONFIG.SAFETY_MOMENTS))
            return CONFIG.SAFETY_MOMENTS;
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    return [];
}
/**
 * Read only used data rows, bounded to expected schema width (avoids getDataRange()).
 * Returns rows excluding header.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {Array<Array<any>>}
 */
function getZoneTrackerDataRows_(sheet) {
    if (!sheet)
        return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return [];
    const sheetLastCol = sheet.getLastColumn();
    const schemaMax = (typeof ZONE_TRACKER_COLUMN_COUNT !== 'undefined' && ZONE_TRACKER_COLUMN_COUNT)
        ? ZONE_TRACKER_COLUMN_COUNT
        : sheetLastCol;
    const colCount = Math.max(1, Math.min(sheetLastCol, schemaMax));
    return sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
}
/**
 * Read only the needed leading columns from a Zone Tracker (bounded to schema width).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} neededColCount - number of columns to read starting at column A (1..N)
 * @return {Array<Array<any>>}
 */
function getZoneTrackerDataRowsBounded_(sheet, neededColCount) {
    if (!sheet)
        return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return [];
    const sheetLastCol = sheet.getLastColumn();
    const schemaMax = (typeof ZONE_TRACKER_COLUMN_COUNT !== 'undefined' && ZONE_TRACKER_COLUMN_COUNT)
        ? ZONE_TRACKER_COLUMN_COUNT
        : sheetLastCol;
    const n = Math.max(1, Number(neededColCount || 0));
    const colCount = Math.max(1, Math.min(n, sheetLastCol, schemaMax));
    return sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
}
/**
 * Read only the rows for a given plant, and only the needed leading columns.
 * This avoids pulling the entire Zone Tracker when a Zone has many plants.
 *
 * Strategy:
 * - Read the Plant column only to find matching rows.
 * - Read matching rows in contiguous segments (few getRange calls).
 * - If the matches are highly fragmented, fall back to a single bounded read + JS filter.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} plantName
 * @param {number} idxPlant0 - 0-based index of the Plant column
 * @param {number} neededColCount - number of columns to read starting at column A (1..N)
 * @return {Array<Array<any>>}
 */
function getZoneTrackerDataRowsForPlantBounded_(sheet, plantName, idxPlant0, neededColCount) {
    if (!sheet)
        return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2)
        return [];
    const keys = getPlantMatchKeys_(plantName);
    if (keys.length === 0 || typeof idxPlant0 !== 'number' || idxPlant0 < 0) {
        // Can't safely filter; return bounded read (callers should handle plant filtering if needed).
        return getZoneTrackerDataRowsBounded_(sheet, neededColCount);
    }
    // Read ONLY the plant column to find matching row numbers.
    const plantCol = idxPlant0 + 1;
    const plantValues = sheet.getRange(2, plantCol, lastRow - 1, 1).getValues();
    const rowNums = [];
    for (let i = 0; i < plantValues.length; i++) {
        const vRaw = (plantValues[i] && plantValues[i][0] !== undefined) ? plantValues[i][0] : '';
        const vKey = normalizePlantKey_(vRaw);
        if (plantKeyMatchesAny_(vKey, keys))
            rowNums.push(i + 2); // sheet row number
    }
    if (rowNums.length === 0)
        return [];
    // Build contiguous segments for batched reads.
    const segments = [];
    let start = rowNums[0];
    let end = rowNums[0];
    for (let i = 1; i < rowNums.length; i++) {
        const r = rowNums[i];
        if (r === end + 1) {
            end = r;
        }
        else {
            segments.push({ start, end });
            start = r;
            end = r;
        }
    }
    segments.push({ start, end });
    // If the data is extremely fragmented, a single bounded read is typically faster.
    if (segments.length > 35) {
        const all = getZoneTrackerDataRowsBounded_(sheet, neededColCount);
        return all.filter(row => {
            const vKey = normalizePlantKey_(row[idxPlant0]);
            return plantKeyMatchesAny_(vKey, keys);
        });
    }
    // Compute safe column count (bounded to schema width).
    const sheetLastCol = sheet.getLastColumn();
    const schemaMax = (typeof ZONE_TRACKER_COLUMN_COUNT !== 'undefined' && ZONE_TRACKER_COLUMN_COUNT)
        ? ZONE_TRACKER_COLUMN_COUNT
        : sheetLastCol;
    const n = Math.max(1, Number(neededColCount || 0));
    const colCount = Math.max(1, Math.min(n, sheetLastCol, schemaMax));
    const out = [];
    segments.forEach(seg => {
        const numRows = seg.end - seg.start + 1;
        if (numRows <= 0)
            return;
        const values = sheet.getRange(seg.start, 1, numRows, colCount).getValues();
        for (let i = 0; i < values.length; i++)
            out.push(values[i]);
    });
    return out;
}
function headerIndex_(headers, name) {
    if (!headers || !headers.length)
        return -1;
    return headers.findIndex(h => String(h || '').trim().toLowerCase() === String(name || '').trim().toLowerCase());
}
function getPlantMeetingData(plantName, options) {
    const includeOpenIssues = !(options && typeof options === 'object' && options.includeOpenIssues === false);
    // Versioned cache key so we can safely change filtering logic without waiting for old cached payloads to expire.
    const key = `meeting:plantData:v6:${plantName || ''}:${includeOpenIssues ? 'full' : 'summary'}`;
    const compute = () => getPlantMeetingDataUncached_(plantName, { includeOpenIssues });

    // Custom caching: don't cache "no previous meeting" results because they could be
    // false negatives during initialization. Only cache positive results.
    if (typeof getOrCache === 'function') {
        const cache = CacheService.getDocumentCache();
        const cached = cache.get(key);
        if (cached) {
            try {
                const parsed = JSON.parse(cached);
                // Only use cache if it has valid meeting data
                if (parsed && parsed.previousMeetingSummary && parsed.previousMeetingSummary.hasPreviousMeeting) {
                    return parsed;
                }
                // Don't use cached "no meetings" result - recompute
            } catch (e) {
                // Invalid cache, recompute
            }
        }

        // Compute fresh result
        const value = compute();

        // Only cache if we found meetings (avoid caching false negatives)
        try {
            if (value && value.previousMeetingSummary && value.previousMeetingSummary.hasPreviousMeeting) {
                cache.put(key, JSON.stringify(value), MEETING_PLANT_CACHE_TTL_SECONDS);
            }
        } catch (e) {
            // Cache write failed, continue anyway
        }

        return value;
    }
    return compute();
}
/**
 * Carry over Outage/TAR planning for a plant if there are still active entries.
 * This supports the workflow where TAR/Outage planning remains visible/editable across meetings
 * until after its scheduled date window.
 */
function getCarryoverOutageTarPlanningForPlant_(plantName) {
    try {
        const plant = String(plantName || '').trim();
        if (!plant)
            return '';
        try {
            ensureMeetingLogSchema_();
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const sheet = getMeetingLogSheet();
        if (!sheet)
            return '';
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return '';
        const needCols = Math.max((SCHEMA && SCHEMA.MEETING_LOG ? (SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING + 1) : 1), (SCHEMA && SCHEMA.MEETING_LOG ? (SCHEMA.MEETING_LOG.PLANT + 1) : 1), (SCHEMA && SCHEMA.MEETING_LOG ? (SCHEMA.MEETING_LOG.MEETING_DATE + 1) : 1));
        const rows = sheet.getRange(2, 1, lastRow - 1, needCols).getValues();
        const plantKeys = getPlantMatchKeys_(plant);
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const toDate = (s) => {
            try {
                const t = String(s || '').trim();
                if (!t)
                    return null;
                // expected yyyy-mm-dd
                if (/^\d{4}-\d{2}-\d{2}$/.test(t)) {
                    const parts = t.split('-').map(x => parseInt(x, 10));
                    const d = new Date(parts[0], parts[1] - 1, parts[2]);
                    return isNaN(d.getTime()) ? null : d;
                }
                const d = new Date(t);
                return isNaN(d.getTime()) ? null : d;
            }
            catch (e) {
                return null;
            }
        };
        for (let i = rows.length - 1; i >= 0; i--) {
            const row = rows[i] || [];
            const rowPlantKey = normalizePlantKey_(row[SCHEMA.MEETING_LOG.PLANT]);
            if (!plantKeyMatchesAny_(rowPlantKey, plantKeys))
                continue;
            // Skip planned meetings - only carry over TAR from completed meetings.
            try {
                const mtg = (typeof rowToMeeting === 'function') ? rowToMeeting(row) : null;
                if (mtg && isPlannedMeetingRecord_(mtg))
                    continue;
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
            const raw = row[SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING];
            const rawStr = (raw === null || raw === undefined) ? '' : String(raw).trim();
            if (!rawStr)
                continue;
            // Structured payload?
            try {
                const parsed = JSON.parse(rawStr);
                const plans = Array.isArray(parsed) ? parsed : (parsed && Array.isArray(parsed.tarPlans) ? parsed.tarPlans : null);
                if (Array.isArray(plans)) {
                    const active = plans.filter((p) => {
                        try {
                            if (!p)
                                return false;
                            // Check if TAR/outage is still active based on dates.
                            // Priority: end date (when TAR completes) > start date > no dates (keep if has content).
                            const end = toDate(p.end);
                            const start = toDate(p.start);
                            // If there's an end date, TAR is active if end date hasn't passed.
                            if (end) {
                                return end.getTime() >= today.getTime();
                            }
                            // If no end date but there's a start date, TAR is active if start date hasn't passed (future planning).
                            // For ongoing TARs with start date in the past, we'll keep them if they have meaningful content.
                            if (start) {
                                // If start is in the future, definitely keep it.
                                if (start.getTime() >= today.getTime())
                                    return true;
                                // If start is in the past but no end date, keep if there's meaningful content (ongoing TAR).
                                const hasContent = (p.name && String(p.name).trim()) ||
                                    (p.notes && String(p.notes).trim()) ||
                                    (Array.isArray(p.actionIds) && p.actionIds.length) ||
                                    (Array.isArray(p.linkedIssueIds) && p.linkedIssueIds.length);
                                return !!hasContent;
                            }
                            // No dates at all: keep if there is any meaningful content (date-agnostic planning).
                            const hasContent = (p.name && String(p.name).trim()) ||
                                (p.notes && String(p.notes).trim()) ||
                                (Array.isArray(p.actionIds) && p.actionIds.length) ||
                                (Array.isArray(p.linkedIssueIds) && p.linkedIssueIds.length);
                            return !!hasContent;
                        }
                        catch (e) {
                            return false;
                        }
                    });
                    if (active.length > 0) {
                        return JSON.stringify({ version: 1, tarPlans: active });
                    }
                    // If nothing active, keep scanning older rows.
                    continue;
                }
            }
            catch (e) {
                // Not JSON, fall through.
            }
            // Legacy string payload - return as-is (client will import as a single note if needed).
            // For legacy text, we can't determine dates easily, so carry it over and let client parser handle it.
            return rawStr;
        }
        return '';
    }
    catch (e) {
        return '';
    }
}
function getPlantMeetingDataUncached_(plantName, options) {
    const includeOpenIssues = !(options && typeof options === 'object' && options.includeOpenIssues === false);
    // When rendering the "Previous Meeting Summary", we want to show more than just Action IDs.
    // These are populated from the last completed meeting row + enriched from Action Tracker / Zone sheet.
    let prevSummaryActionIds_ = [];
    let prevSummaryAllActionIds_ = [];
    const prevSummaryDetailsById_ = {};
    const result = {
        previousMeetingSummary: { hasPreviousMeeting: false, itemsClosed: 0, newItemsAdded: 0, carryoverItems: 0 },
        agendaStats: {
            openItems: 0,
            overdueItems: 0,
            criticalItems: 0,
            mocPending: 0,
            woOpen: 0,
            equipmentInstrumentation: 0,
            optimizationEfforts: 0,
            sioProcessEngineerCases: 0
        },
        openIssues: []
    };
    try {
        // Last meeting for this plant (Meeting Log is small)
        let lastMeetingId = '';
        let lastMeetingDateMs = 0;
        let lastMeetingRow = null;
        // Retry logic: If the first read fails (e.g., after schema migration), try once more.
        // This handles the rare case where flush() completes but the V8 isolate has stale references.
        let attempts = 0;
        const maxAttempts = 2;
        while (attempts < maxAttempts) {
            attempts++;
            try {
                ensureMeetingLogSchema_();
                // After schema migration, re-acquire fresh sheet reference to avoid stale data
                const ss = SpreadsheetApp.getActiveSpreadsheet();
                const sheetName = (typeof CONFIG !== 'undefined' && CONFIG.SHEET_NAMES && CONFIG.SHEET_NAMES.MEETING_LOG) ? CONFIG.SHEET_NAMES.MEETING_LOG : 'Meeting Log';
                const sheet = ss.getSheetByName(sheetName);
                if (!sheet) {
                    if (attempts < maxAttempts) {
                        Utilities.sleep(50);
                        continue;
                    }
                    break;
                }
                const lastRow = sheet.getLastRow();
                if (lastRow >= 2) {
                    // Read through Outage/TAR Planning so we can show meaningful "previous meeting" details.
                    const needCols = Math.max(3, (SCHEMA && SCHEMA.MEETING_LOG ? (SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING + 1) : 3));
                    const rows = sheet.getRange(2, 1, lastRow - 1, needCols).getValues();
                    const plantKeys = getPlantMatchKeys_(plantName);
                    for (let i = rows.length - 1; i >= 0; i--) {
                        const r = rows[i] || [];
                        // Skip planned meeting records when searching for "previous meeting"
                        try {
                            const mtg = (typeof rowToMeeting === 'function') ? rowToMeeting(r) : null;
                            if (mtg && isPlannedMeetingRecord_(mtg))
                                continue;
                        }
                        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                        const rowPlantKey = normalizePlantKey_(r[SCHEMA.MEETING_LOG.PLANT]);
                        if (plantKeyMatchesAny_(rowPlantKey, plantKeys)) {
                            lastMeetingRow = r;
                            lastMeetingId = r[SCHEMA.MEETING_LOG.MEETING_ID] || '';
                            const d = r[SCHEMA.MEETING_LOG.MEETING_DATE];
                            if (d)
                                lastMeetingDateMs = new Date(d).getTime();
                            break;
                        }
                    }
                }
                break; // Success, exit retry loop
            }
            catch (e) {
                if (attempts < maxAttempts) {
                    // Reset schema verification flag to force re-check on retry
                    meetingLogSchemaVerified_ = false;
                    Utilities.sleep(50);
                }
            }
        }
        if (lastMeetingId) {
            result.previousMeetingSummary.hasPreviousMeeting = true;
            result.previousMeetingSummary.meetingId = lastMeetingId;
            result.previousMeetingSummary.meetingDate = new Date(lastMeetingDateMs);
        }
        // Include rich details from the last meeting log row (items/notes/outages).
        try {
            if (lastMeetingRow && lastMeetingRow.length) {
                const actionItemsRaw = (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.ACTION_ITEMS >= 0)
                    ? String(lastMeetingRow[SCHEMA.MEETING_LOG.ACTION_ITEMS] || '')
                    : '';
                const actionIds = actionItemsRaw
                    ? actionItemsRaw.split(',').map(s => String(s || '').trim()).filter(Boolean)
                    : [];
                // Also gather TAR-linked action IDs from the last meeting (so TAR section can show details too).
                const tarRaw = (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING >= 0)
                    ? String(lastMeetingRow[SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING] || '')
                    : '';
                const tarActionIds = [];
                try {
                    const parsed = JSON.parse(String(tarRaw || '').trim() || 'null');
                    const plans = Array.isArray(parsed) ? parsed : (parsed && Array.isArray(parsed.tarPlans) ? parsed.tarPlans : null);
                    if (Array.isArray(plans)) {
                        plans.forEach((p) => {
                            try {
                                if (p && Array.isArray(p.actionIds)) {
                                    p.actionIds.forEach((x) => {
                                        const id = String(x || '').trim();
                                        if (id)
                                            tarActionIds.push(id);
                                    });
                                }
                            }
                            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                        });
                    }
                }
                catch (e) {
                    // If TAR is legacy text, client will still render it; we just can't reliably extract IDs here.
                }
                // Stash IDs for later Zone-sheet enrichment (we already scan the Zone sheet for agenda stats).
                prevSummaryActionIds_ = actionIds.slice();
                prevSummaryAllActionIds_ = Array.from(new Set(actionIds
                    .concat(tarActionIds)
                    .map(x => String(x || '').trim())
                    .filter(Boolean)));
                // Best-effort: pull details from Action Tracker when available (Zone sheet fallback is applied later).
                // Skip this expensive lookup for summary-only requests (includeOpenIssues=false)
                try {
                    if (includeOpenIssues && prevSummaryAllActionIds_.length > 0 && typeof getAction === 'function') {
                        prevSummaryAllActionIds_.forEach((id) => {
                            try {
                                const action = getAction(id);
                                if (!action)
                                    return;
                                const cat = String(action.category || '').trim();
                                const tag = String(action.systemTag || '').trim();
                                const desc = String(action.issueDescription || '').trim();
                                if (cat || tag || desc) {
                                    prevSummaryDetailsById_[id] = {
                                        actionId: id,
                                        category: cat,
                                        systemTag: tag,
                                        description: desc.substring(0, 180)
                                    };
                                }
                            }
                            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                        });
                    }
                }
                catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                result.previousMeetingSummary.actionItems = actionItemsRaw;
                // Filled later (after we read Zone sheet rows) so category/description are present even when Action Tracker is missing.
                result.previousMeetingSummary.actionDetails = [];
                result.previousMeetingSummary.actionDetailsById = prevSummaryDetailsById_;
                result.previousMeetingSummary.notes =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.NOTES >= 0)
                        ? String(lastMeetingRow[SCHEMA.MEETING_LOG.NOTES] || '')
                        : '';
                result.previousMeetingSummary.outageTarPlanning =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING >= 0)
                        ? String(lastMeetingRow[SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING] || '')
                        : '';
                result.previousMeetingSummary.agendaTopics =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.AGENDA_TOPICS >= 0)
                        ? String(lastMeetingRow[SCHEMA.MEETING_LOG.AGENDA_TOPICS] || '')
                        : '';
                result.previousMeetingSummary.safetyMoment =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.SAFETY_MOMENT >= 0)
                        ? String(lastMeetingRow[SCHEMA.MEETING_LOG.SAFETY_MOMENT] || '')
                        : '';
                result.previousMeetingSummary.issuesOpened =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.ISSUES_OPENED >= 0)
                        ? Number(lastMeetingRow[SCHEMA.MEETING_LOG.ISSUES_OPENED] || 0)
                        : 0;
                result.previousMeetingSummary.issuesUpdated =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.ISSUES_UPDATED >= 0)
                        ? Number(lastMeetingRow[SCHEMA.MEETING_LOG.ISSUES_UPDATED] || 0)
                        : 0;
                result.previousMeetingSummary.issuesResolved =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.ISSUES_RESOLVED >= 0)
                        ? Number(lastMeetingRow[SCHEMA.MEETING_LOG.ISSUES_RESOLVED] || 0)
                        : 0;
                result.previousMeetingSummary.totalIssues =
                    (SCHEMA && SCHEMA.MEETING_LOG && SCHEMA.MEETING_LOG.TOTAL_ISSUES >= 0)
                        ? Number(lastMeetingRow[SCHEMA.MEETING_LOG.TOTAL_ISSUES] || 0)
                        : 0;
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const zone = (typeof getZoneForPlant === 'function')
            ? getZoneForPlant(String(plantName || '').trim())
            : (typeof getZoneFromPlant === 'function' ? getZoneFromPlant(String(plantName || '').trim()) : null);
        if (!zone)
            return result;
        const zoneSheet = getZoneSheet(zone);
        if (!zoneSheet)
            return result;
        // Use raw values for headers (faster than getDisplayValues and sufficient for header matching).
        const headers = zoneSheet.getRange(1, 1, 1, zoneSheet.getLastColumn()).getValues()[0] || [];
        const idxPlant = headerIndex_(headers, 'Plant');
        const idxStatus = headerIndex_(headers, 'Status');
        const idxPriority = headerIndex_(headers, 'Priority');
        const idxTarget = headerIndex_(headers, 'Target Date');
        const idxMoc = headerIndex_(headers, 'MOC Status');
        const idxWo = headerIndex_(headers, 'WO Status');
        const idxEntered = headerIndex_(headers, 'Date Entered');
        const idxModified = headerIndex_(headers, 'Date Modified');
        const idxActionId = headerIndex_(headers, 'Action ID');
        const idxSystemTag = headerIndex_(headers, 'System Tag');
        const idxCategory = headerIndex_(headers, 'Category');
        let idxSubCategory = headerIndex_(headers, 'Sub-Category');
        if (idxSubCategory < 0)
            idxSubCategory = headerIndex_(headers, 'Sub Category');
        const idxDesc = headerIndex_(headers, 'Issue Description');
        const idxResp = headerIndex_(headers, 'Responsible');
        // Read only as many columns as we actually need (usually far less than the full 52).
        const idxsBase = [
            idxPlant, idxStatus, idxPriority, idxTarget, idxMoc, idxWo,
            idxEntered, idxModified, idxCategory, idxSubCategory, idxResp
        ];
        const needDetailsCols = includeOpenIssues || (Array.isArray(prevSummaryAllActionIds_) && prevSummaryAllActionIds_.length > 0);
        const idxs = (needDetailsCols
            ? idxsBase.concat([idxActionId, idxSystemTag, idxDesc])
            : idxsBase).filter(i => typeof i === 'number' && i >= 0);
        const maxIdx = idxs.length ? Math.max.apply(null, idxs) : -1;
        const data = (maxIdx >= 0)
            ? getZoneTrackerDataRowsForPlantBounded_(zoneSheet, plantName, idxPlant, maxIdx + 1)
            : getZoneTrackerDataRowsForPlantBounded_(zoneSheet, plantName, idxPlant, 1);
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const plantKeys = getPlantMatchKeys_(plantName);
        const prevIdSet = {};
        try {
            if (Array.isArray(prevSummaryAllActionIds_) && prevSummaryAllActionIds_.length > 0) {
                prevSummaryAllActionIds_.forEach((id) => { prevIdSet[String(id || '').trim()] = true; });
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        for (let i = 0; i < data.length; i++) {
            const row = data[i];
            // Data is pre-filtered to the plant when possible; keep a defensive guard.
            if (idxPlant >= 0) {
                const vKey = normalizePlantKey_(row[idxPlant]);
                if (vKey && plantKeys.length && !plantKeyMatchesAny_(vKey, plantKeys))
                    continue;
            }
            const status = idxStatus >= 0 ? row[idxStatus] : '';
            const isOpen = status !== 'Complete' && status !== 'Closed' && status !== 'Cancelled';
            // Enrich prior-meeting Action IDs with details from the Zone sheet (fallback when Action Tracker doesn't have them).
            try {
                if (needDetailsCols && idxActionId >= 0) {
                    const id = String(row[idxActionId] || '').trim();
                    if (id && prevIdSet[id]) {
                        const existing = prevSummaryDetailsById_[id] || {};
                        const cat = String((idxCategory >= 0 ? row[idxCategory] : '') || '').trim();
                        const tag = String((idxSystemTag >= 0 ? row[idxSystemTag] : '') || '').trim();
                        const desc = String((idxDesc >= 0 ? row[idxDesc] : '') || '').trim();
                        prevSummaryDetailsById_[id] = {
                            actionId: id,
                            category: String(existing.category || '').trim() || cat,
                            systemTag: String(existing.systemTag || '').trim() || tag,
                            description: String(existing.description || '').trim() || String(desc || '').substring(0, 180)
                        };
                    }
                }
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
            const targetDate = idxTarget >= 0 && row[idxTarget] ? new Date(row[idxTarget]) : null;
            const isOverdue = !!(isOpen && targetDate && !isNaN(targetDate.getTime()) && targetDate < today);
            if (isOpen) {
                result.agendaStats.openItems++;
                if (isOverdue)
                    result.agendaStats.overdueItems++;
                const priority = idxPriority >= 0 ? row[idxPriority] : '';
                if (priority === 'Critical' || priority === 'High')
                    result.agendaStats.criticalItems++;
                // Additional agenda buckets (best-effort based on existing Zone Tracker columns)
                const category = idxCategory >= 0 ? String(row[idxCategory] || '').trim() : '';
                const responsible = idxResp >= 0 ? String(row[idxResp] || '').trim() : '';
                const equipmentCats = [
                    'Equipment',
                    'Instrumentation',
                    'Valve',
                    'Auxiliary Systems',
                    'Cryogenic Systems',
                    'Rotating Equipment',
                    'Safety Systems',
                    'Stationary Equipment'
                ];
                if (category && equipmentCats.indexOf(category) >= 0)
                    result.agendaStats.equipmentInstrumentation++;
                if (category && category.toLowerCase() === 'optimization')
                    result.agendaStats.optimizationEfforts++;
                if (responsible && responsible.toLowerCase().indexOf('sio process engineer') >= 0)
                    result.agendaStats.sioProcessEngineerCases++;
                const moc = idxMoc >= 0 ? row[idxMoc] : '';
                if (moc && moc !== 'Complete' && moc !== 'Not Required' && moc !== 'N/A')
                    result.agendaStats.mocPending++;
                const wo = idxWo >= 0 ? row[idxWo] : '';
                if (wo && wo !== 'Complete' && wo !== 'Closed' && wo !== 'N/A')
                    result.agendaStats.woOpen++;
                if (includeOpenIssues && result.openIssues.length < MEETING_OPEN_ISSUES_LIMIT) {
                    // Never let an optional field formatting error wipe out the open-item list.
                    try {
                        const tz = (function () {
                            try {
                                if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SYSTEM && CONFIG.SYSTEM.TIMEZONE) {
                                    return String(CONFIG.SYSTEM.TIMEZONE || '').trim();
                                }
                            }
                            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                            try {
                                return Session.getScriptTimeZone();
                            }
                            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                            return 'GMT';
                        })();
                        const targetDateDisplay = (function () {
                            try {
                                if (!targetDate || isNaN(targetDate.getTime()))
                                    return '';
                                // Prefer shared formatter when available; fall back to Utilities.formatDate.
                                try {
                                    if (typeof formatDateTime === 'function')
                                        return String(formatDateTime(targetDate, 'short') || '');
                                }
                                catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                                return Utilities.formatDate(targetDate, tz, 'MM/dd/yyyy');
                            }
                            catch (e) {
                                return '';
                            }
                        })();
                        result.openIssues.push({
                            actionId: idxActionId >= 0 ? row[idxActionId] : '',
                            systemTag: idxSystemTag >= 0 ? row[idxSystemTag] : '',
                            category: idxCategory >= 0 ? row[idxCategory] : '',
                            subCategory: idxSubCategory >= 0 ? row[idxSubCategory] : '',
                            description: String(idxDesc >= 0 ? row[idxDesc] : '').substring(0, 200),
                            responsible: idxResp >= 0 ? row[idxResp] : '',
                            targetDate: targetDateDisplay,
                            priority: priority || 'Medium',
                            status: status || '',
                            isOverdue: isOverdue,
                            mocStatus: idxMoc >= 0 ? row[idxMoc] : '',
                            woStatus: idxWo >= 0 ? row[idxWo] : ''
                        });
                    }
                    catch (e) {
                        // Minimal fallback entry (better than returning no list).
                        try {
                            result.openIssues.push({
                                actionId: idxActionId >= 0 ? row[idxActionId] : '',
                                systemTag: idxSystemTag >= 0 ? row[idxSystemTag] : '',
                                category: idxCategory >= 0 ? row[idxCategory] : '',
                                subCategory: idxSubCategory >= 0 ? row[idxSubCategory] : '',
                                description: '',
                                responsible: idxResp >= 0 ? row[idxResp] : '',
                                targetDate: '',
                                priority: priority || 'Medium',
                                status: status || '',
                                isOverdue: isOverdue,
                                mocStatus: '',
                                woStatus: ''
                            });
                        }
                        catch (e2) { Logger.log('WARN: MeetingManagement — ' + (e2 && e2.message || e2)); }
                    }
                }
            }
            // Previous meeting stats
            if (lastMeetingDateMs > 0) {
                if (isOpen && idxEntered >= 0 && row[idxEntered]) {
                    const enteredMs = new Date(row[idxEntered]).getTime();
                    if (enteredMs > lastMeetingDateMs)
                        result.previousMeetingSummary.newItemsAdded++;
                }
                if (!isOpen && (status === 'Complete' || status === 'Closed') && idxModified >= 0 && row[idxModified]) {
                    const modifiedMs = new Date(row[idxModified]).getTime();
                    if (modifiedMs > lastMeetingDateMs)
                        result.previousMeetingSummary.itemsClosed++;
                }
            }
        }
        // Finalize previous-meeting action detail arrays (stable order, JSON-safe).
        try {
            if (result && result.previousMeetingSummary && Array.isArray(prevSummaryActionIds_)) {
                result.previousMeetingSummary.actionDetails =
                    prevSummaryActionIds_.map((id) => {
                        const key = String(id || '').trim();
                        const d = prevSummaryDetailsById_[key] || {};
                        return {
                            actionId: key,
                            category: String(d.category || '').trim(),
                            systemTag: String(d.systemTag || '').trim(),
                            description: String(d.description || '').trim()
                        };
                    });
                result.previousMeetingSummary.actionDetailsById = prevSummaryDetailsById_;
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        result.previousMeetingSummary.carryoverItems = result.agendaStats.openItems;
        return result;
    }
    catch (e) {
        return result;
    }
}
/**
 * Start a new meeting session and create a Meeting Log row
 * @param {Object} sessionData - Session config: plant, meetingType, meetingDate, attendees, noAttendees, agendaTopics, safetyMoment, outageTarPlanning
 * @return {{ success: boolean, meetingId?: string, error?: string }}
 */
function startMeetingSession(sessionData) {
    if (!isFeatureEnabled('MEETING_TRACKING')) {
        return { success: false, error: 'Meeting tracking is not enabled' };
    }
    try {
        const meetingDate = (sessionData && sessionData.meetingDate)
            ? ((typeof parseDateInputLocal === 'function')
                ? (parseDateInputLocal(sessionData.meetingDate, true) || new Date())
                : new Date(sessionData.meetingDate))
            : new Date();
        const attendees = sessionData && sessionData.attendees ? sessionData.attendees : [];
        const noAttendees = !!(sessionData && sessionData.noAttendees);
        ensureMeetingLogSchema_();
        // Carry over Outage/TAR planning from the last active plan for this plant (if any).
        let carryoverTar = '';
        try {
            carryoverTar = getCarryoverOutageTarPlanningForPlant_(String(sessionData && sessionData.plant ? sessionData.plant : ''));
        }
        catch (e) {
            carryoverTar = '';
        }
        const created = createMeeting({
            plant: sessionData.plant,
            meetingType: sessionData.meetingType,
            meetingDate: meetingDate,
            attendees: attendees,
            noAttendees: noAttendees,
            agendaTopics: sessionData.agendaTopics || '',
            safetyMoment: sessionData.safetyMoment || '',
            outageTarPlanning: carryoverTar || ''
        });
        if (!created || !created.success) {
            const err = (created && created.error) ? created.error :
                (created && created.errors && Array.isArray(created.errors)) ? created.errors.join('\n') :
                    'Failed to create meeting';
            return { success: false, error: err };
        }
        const props = PropertiesService.getUserProperties();
        props.setProperty('CURRENT_MEETING_ID', created.meetingId);
        props.setProperty('CURRENT_MEETING_PLANT', sessionData.plant || '');
        return {
            success: true,
            meetingId: created.meetingId,
            // For speed + reliability, the client loads open issues asynchronously after the UI is visible.
            openIssues: [],
            openIssuesDeferred: true,
            outageTarPlanning: carryoverTar || ''
        };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Lightweight endpoint: return only the open issues list for a plant.
 * Intended to be called after the meeting UI is already visible (async/background).
 */
function getPlantOpenIssuesClient_(plantName, limit) {
    try {
        const n = Math.max(0, Number(limit || MEETING_OPEN_ISSUES_LIMIT) || MEETING_OPEN_ISSUES_LIMIT);
        const plantData = getPlantMeetingData(plantName) || {};
        const list = Array.isArray(plantData.openIssues) ? plantData.openIssues : [];
        const out = list.slice(0, n);
        return JSON.parse(JSON.stringify(out));
    }
    catch (e) {
        return [];
    }
}
/**
 * Lightweight endpoint: return only agenda stats + previous meeting summary for a plant (no open issue list payload).
 * Used by the setup modal plant selector to keep it snappy.
 */
function getPlantMeetingSummaryClient_(plantName) {
    try {
        const plantData = getPlantMeetingData(plantName, { includeOpenIssues: false }) || {};
        const out = {
            previousMeetingSummary: plantData.previousMeetingSummary || { hasPreviousMeeting: false, itemsClosed: 0, newItemsAdded: 0, carryoverItems: 0 },
            agendaStats: plantData.agendaStats || {
                openItems: 0,
                overdueItems: 0,
                criticalItems: 0,
                mocPending: 0,
                woOpen: 0,
                equipmentInstrumentation: 0,
                optimizationEfforts: 0,
                sioProcessEngineerCases: 0
            }
        };
        return JSON.parse(JSON.stringify(out));
    }
    catch (e) {
        return {
            previousMeetingSummary: { hasPreviousMeeting: false, itemsClosed: 0, newItemsAdded: 0, carryoverItems: 0 },
            agendaStats: {
                openItems: 0,
                overdueItems: 0,
                criticalItems: 0,
                mocPending: 0,
                woOpen: 0,
                equipmentInstrumentation: 0,
                optimizationEfforts: 0,
                sioProcessEngineerCases: 0
            }
        };
    }
}
/**
 * Debug helper: inspect plant matching + sheet/header detection for meeting data.
 * Intended to be called from a menu action and shared back for troubleshooting.
 */
function debugMeetingPlantDataClient_(plantName) {
    const dbg = {
        plantInput: String(plantName || ''),
        plantKeys: [],
        zone: '',
        zoneSheetFound: false,
        zoneSheetName: '',
        zoneSheetLastRow: 0,
        zoneSheetLastCol: 0,
        headersSample: [],
        headerIdx: {},
        matchedRows: 0,
        meetingLogFound: false,
        meetingLogName: '',
        meetingLogLastRow: 0,
        lastMeetingMatch: null,
        samplePlantValues: [],
        summary: null,
        error: ''
    };
    try {
        dbg.plantKeys = getPlantMatchKeys_(plantName);
        dbg.zone =
            (typeof getZoneForPlant === 'function')
                ? (getZoneForPlant(String(plantName || '').trim()) || '')
                : ((typeof getZoneFromPlant === 'function') ? (getZoneFromPlant(String(plantName || '').trim()) || '') : '');
        // Meeting Log scan (first 3 cols)
        try {
            try {
                ensureMeetingLogSchema_();
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
            const ms = getMeetingLogSheet();
            dbg.meetingLogFound = !!ms;
            dbg.meetingLogName = ms ? ms.getName() : '';
            dbg.meetingLogLastRow = ms ? ms.getLastRow() : 0;
            if (ms && dbg.meetingLogLastRow >= 2) {
                const rows = ms.getRange(2, 1, Math.min(50, dbg.meetingLogLastRow - 1), 3).getValues();
                const plantVals = rows.map(r => r[SCHEMA.MEETING_LOG.PLANT]);
                dbg.samplePlantValues = plantVals.slice(0, 20).map(v => String(v));
                const keys = getPlantMatchKeys_(plantName);
                for (let i = rows.length - 1; i >= 0; i--) {
                    const rowPlantKey = normalizePlantKey_(rows[i][SCHEMA.MEETING_LOG.PLANT]);
                    if (plantKeyMatchesAny_(rowPlantKey, keys)) {
                        dbg.lastMeetingMatch = {
                            meetingId: rows[i][SCHEMA.MEETING_LOG.MEETING_ID],
                            meetingDate: rows[i][SCHEMA.MEETING_LOG.MEETING_DATE],
                            plant: rows[i][SCHEMA.MEETING_LOG.PLANT]
                        };
                        break;
                    }
                }
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // Zone sheet scan
        try {
            const zs = dbg.zone ? getZoneSheet(dbg.zone) : null;
            dbg.zoneSheetFound = !!zs;
            dbg.zoneSheetName = zs ? zs.getName() : '';
            dbg.zoneSheetLastRow = zs ? zs.getLastRow() : 0;
            dbg.zoneSheetLastCol = zs ? zs.getLastColumn() : 0;
            if (zs && dbg.zoneSheetLastCol > 0) {
                const headers = zs.getRange(1, 1, 1, dbg.zoneSheetLastCol).getValues()[0] || [];
                dbg.headersSample = headers.slice(0, 25).map(h => String(h));
                const idxPlant = headerIndex_(headers, 'Plant');
                const idxStatus = headerIndex_(headers, 'Status');
                const idxPriority = headerIndex_(headers, 'Priority');
                const idxTarget = headerIndex_(headers, 'Target Date');
                const idxMoc = headerIndex_(headers, 'MOC Status');
                const idxWo = headerIndex_(headers, 'WO Status');
                const idxActionId = headerIndex_(headers, 'Action ID');
                const idxCat = headerIndex_(headers, 'Category');
                dbg.headerIdx = {
                    plant: idxPlant,
                    status: idxStatus,
                    priority: idxPriority,
                    targetDate: idxTarget,
                    mocStatus: idxMoc,
                    woStatus: idxWo,
                    actionId: idxActionId,
                    category: idxCat
                };
                if (dbg.zoneSheetLastRow >= 2 && idxPlant >= 0) {
                    const col = idxPlant + 1;
                    const values = zs.getRange(2, col, Math.min(200, dbg.zoneSheetLastRow - 1), 1).getValues();
                    const keys = getPlantMatchKeys_(plantName);
                    let matched = 0;
                    for (let i = 0; i < values.length; i++) {
                        const vKey = normalizePlantKey_(values[i][0]);
                        if (plantKeyMatchesAny_(vKey, keys))
                            matched++;
                    }
                    dbg.matchedRows = matched;
                }
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            const summary = getPlantMeetingData(plantName, { includeOpenIssues: false });
            dbg.summary = {
                previousMeetingSummary: summary && summary.previousMeetingSummary ? summary.previousMeetingSummary : null,
                agendaStats: summary && summary.agendaStats ? summary.agendaStats : null
            };
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    }
    catch (e) {
        dbg.error = String(e && e.message ? e.message : e);
    }
    try {
        return JSON.parse(JSON.stringify(dbg));
    }
    catch (e) {
        return dbg;
    }
}
function getCurrentMeetingSession() {
    try {
        const props = PropertiesService.getUserProperties();
        const meetingId = props.getProperty('CURRENT_MEETING_ID');
        if (!meetingId)
            return null;
        const meeting = (typeof getMeeting === 'function') ? getMeeting(meetingId) : null;
        if (!meeting)
            return { meetingId };
        return {
            meetingId,
            plant: meeting.plant,
            zone: meeting.zone,
            meetingType: meeting.meetingType,
            meetingDate: meeting.meetingDate,
            totalIssues: meeting.totalIssues || 0
        };
    }
    catch (e) {
        return null;
    }
}
/**
 * Cancel the current meeting session and delete the Meeting Log row
 * @return {{ success: boolean, meetingId?: string, deleted?: boolean, error?: string }}
 */
function cancelMeetingSession() {
    const props = PropertiesService.getUserProperties();
    const meetingId = props.getProperty('CURRENT_MEETING_ID');
    // Always clear props even if nothing to cancel
    const clearProps = () => {
        props.deleteProperty('CURRENT_MEETING_ID');
        props.deleteProperty('CURRENT_MEETING_PLANT');
    };
    if (!meetingId) {
        clearProps();
        return { success: true, message: 'No active meeting to cancel' };
    }
    try {
        ensureMeetingLogSchema_();
        const sheet = getMeetingLogSheet();
        const data = sheet.getDataRange().getValues();
        const meetingIdCol = SCHEMA.MEETING_LOG.MEETING_ID;
        let deleted = false;
        for (let i = 1; i < data.length; i++) {
            if (data[i][meetingIdCol] === meetingId) {
                sheet.deleteRow(i + 1);
                deleted = true;
                break;
            }
        }
        clearProps();
        return { success: true, meetingId, deleted };
    }
    catch (e) {
        clearProps();
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Clear the current meeting session pointer for the active user (does NOT delete any Meeting Log rows).
 * This is safer than `cancelMeetingSession()` when you just want to start a new meeting.
 */
function clearMeetingSessionOnly_() {
    try {
        const props = PropertiesService.getUserProperties();
        props.deleteProperty('CURRENT_MEETING_ID');
        props.deleteProperty('CURRENT_MEETING_PLANT');
        return { success: true };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
/**
 * Process meeting form submission: update meeting record, create zone entries, send notifications
 * @param {Object} formData - Form payload: meetingId, plant, meetingDate, meetingType, issues, issuesResolved, issuesUpdated, minutes, etc.
 * @return {{ success: boolean, meetingId?: string, createdActions?: Array, errors?: Array, error?: string }}
 */
function processMeetingFormSubmission(formData) {
    try {
        const meetingId = formData && formData.meetingId ? String(formData.meetingId) : '';
        if (!meetingId)
            return { success: false, error: 'Missing meetingId' };
        const plant = formData.plant;
        const zone = (typeof getZoneForPlant === 'function') ? getZoneForPlant(plant) : getZoneFromPlant(plant);
        const issuesResolved = Number(formData.issuesResolved || 0);
        const issuesUpdated = Number(formData.issuesUpdated || 0);
        const createdActions = [];
        const emailActions = [];
        const errors = [];
        const issues = Array.isArray(formData.issues) ? formData.issues : [];
        for (let i = 0; i < issues.length; i++) {
            const issue = issues[i] || {};
            try {
                const actionResult = createZoneEntry({
                    plant,
                    meetingDate: formData.meetingDate,
                    sourceCode: formData.meetingType,
                    systemTag: issue.systemTag,
                    category: issue.category,
                    subCategory: issue.subCategory || issue.subcategory || '',
                    productionImpact: issue.productionImpact,
                    issueDescription: issue.issueDescription,
                    immediateAction: issue.immediateAction,
                    responsible: issue.responsible,
                    targetDate: issue.targetDate,
                    priority: issue.productionRisk || issue.priority || 'Medium',
                    status: 'Open',
                    roccSupport: issue.roccSupport,
                    roccType: issue.roccRequestType || issue.roccType,
                    roccNotes: issue.roccDetails || issue.roccNotes
                }, zone);
                if (actionResult && actionResult.success) {
                    createdActions.push(actionResult);
                    try {
                        emailActions.push({
                            actionId: actionResult.actionId,
                            issueDescription: issue.issueDescription || '',
                            responsible: issue.responsible || '',
                            targetDate: issue.targetDate || ''
                        });
                    }
                    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
                }
                else {
                    errors.push(`Issue ${i + 1}: ${actionResult && actionResult.error ? actionResult.error : 'Unknown error'}`);
                }
            }
            catch (e) {
                errors.push(`Issue ${i + 1}: ${String(e && e.message ? e.message : e)}`);
            }
        }
        const issuesOpened = createdActions.length;
        const totalIssues = issuesResolved + issuesUpdated + issuesOpened;
        const actionIds = createdActions.map(a => a.actionId).filter(Boolean);
        // Update the meeting record with summary fields.
        let meetingUpdated = false;
        try {
            ensureMeetingLogSchema_();
            const upd = updateMeeting(meetingId, {
                attendees: formData.attendees,
                noAttendees: !!formData.noAttendees,
                agendaTopics: formData.agendaTopics || '',
                issuesResolved,
                issuesUpdated,
                issuesOpened,
                totalIssues,
                safetyMoment: formData.safetyMoment || '',
                notes: formData.meetingNotes || '',
                outageTarPlanning: formData.outageTarPlanning || '',
                actionItems: actionIds.join(', ')
            });
            meetingUpdated = !(upd && upd.success === false);
        }
        catch (e) {
            errors.push('Meeting update failed: ' + String(e && e.message ? e.message : e));
        }
        // Auto-email meeting summary (non-blocking)
        let emailSent = false;
        let emailTo = '';
        let emailError = '';
        try {
            const meetingForEmail = {
                meetingId,
                plant,
                zone,
                meetingType: formData.meetingType || '',
                meetingDate: formData.meetingDate || '',
                attendees: Array.isArray(formData.attendees) ? formData.attendees.join(', ') : (formData.attendees || ''),
                agendaTopics: formData.agendaTopics || '',
                safetyMoment: formData.safetyMoment || '',
                notes: formData.meetingNotes || '',
                outageTarPlanning: formData.outageTarPlanning || '',
                issuesResolved,
                issuesUpdated,
                issuesOpened,
                totalIssues,
                meetingUpdated: !!meetingUpdated
            };
            const emailResult = maybeSendMeetingSummaryEmailOnComplete_(meetingForEmail, emailActions);
            if (emailResult && emailResult.sent) {
                emailSent = true;
                emailTo = emailResult.to || '';
            }
            else if (emailResult && emailResult.error) {
                emailError = String(emailResult.error || '');
            }
        }
        catch (e) {
            emailError = String(e && e.message ? e.message : e);
        }
        if (emailError) {
            errors.push('Meeting summary email failed: ' + emailError);
        }
        // Clear meeting session props
        try {
            const props = PropertiesService.getUserProperties();
            props.deleteProperty('CURRENT_MEETING_ID');
            props.deleteProperty('CURRENT_MEETING_PLANT');
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // Provide a lightweight snapshot for the client completion modal.
        // (Helpful when no issues were opened/updated/resolved, but open backlog + TAR still matter.)
        let openBacklog = null;
        let openOverdue = null;
        let openCritical = null;
        try {
            const plantName = plant ? String(plant).trim() : '';
            if (plantName) {
                const plantData = getPlantMeetingData(plantName, { includeOpenIssues: false }) || {};
                const a = plantData.agendaStats || {};
                openBacklog = Number(a.openItems || 0);
                openOverdue = Number(a.overdueItems || 0);
                openCritical = Number(a.criticalItems || 0);
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        let tarPlansCount = null;
        try {
            const raw = formData && formData.outageTarPlanning ? String(formData.outageTarPlanning) : '';
            const s = String(raw || '').trim();
            if (!s) {
                tarPlansCount = 0;
            }
            else {
                try {
                    const parsed = JSON.parse(s);
                    const plans = Array.isArray(parsed) ? parsed : (parsed && Array.isArray(parsed.tarPlans) ? parsed.tarPlans : []);
                    tarPlansCount = Array.isArray(plans) ? plans.length : 0;
                }
                catch (e) {
                    // Legacy string payload: best-effort count of numbered entries (fallback to 1).
                    const m = s.match(/(^|\n)\s*\d+\)\s+/g);
                    tarPlansCount = m && m.length ? m.length : 1;
                }
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        return {
            success: true,
            meetingId,
            issuesOpened,
            issuesUpdated,
            issuesResolved,
            totalIssues,
            openBacklog,
            openOverdue,
            openCritical,
            tarPlansCount,
            errors: errors.length ? errors : null,
            emailSent: emailSent,
            emailTo: emailTo
        };
    }
    catch (e) {
        return { success: false, error: String(e && e.message ? e.message : e) };
    }
}
function maybeSendMeetingSummaryEmailOnComplete_(meeting, actions) {
    try {
        // Toggle: system setting "autoEmailMeetingSummary" (true/false/yes/no). Default: true.
        let enabledSetting = null;
        try {
            enabledSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('autoEmailMeetingSummary') : null;
        }
        catch (e) {
            enabledSetting = null;
        }
        const enabled = enabledSetting === null || enabledSetting === undefined || String(enabledSetting).trim() === ''
            ? true
            : ['true', 'yes', 'y', '1', 'on'].includes(String(enabledSetting).trim().toLowerCase());
        if (!enabled)
            return { sent: false, skipped: true, reason: 'autoEmailMeetingSummary disabled' };
        if (typeof getMeetingSummaryTemplate !== 'function' || typeof sendEmail !== 'function') {
            return { sent: false, error: 'Email templates not installed (getMeetingSummaryTemplate/sendEmail missing)' };
        }
        const recips = getMeetingSummaryRecipients_(meeting);
        const toList = recips.to || [];
        const ccList = recips.cc || [];
        if (!toList.length)
            return { sent: false, skipped: true, reason: 'No recipients configured' };
        const subject = `📋 Meeting Summary - ${String(meeting && meeting.meetingId ? meeting.meetingId : '').trim()} | ${String(meeting && meeting.plant ? meeting.plant : '').trim()}`;
        // Include a snapshot of current open actions for the plant.
        let openActions = [];
        try {
            const plantName = meeting && meeting.plant ? String(meeting.plant) : '';
            const plantData = plantName ? (getPlantMeetingData(plantName) || {}) : {};
            openActions = Array.isArray(plantData.openIssues) ? plantData.openIssues : [];
        }
        catch (e) {
            openActions = [];
        }
        const html = getMeetingSummaryTemplate(meeting, Array.isArray(actions) ? actions : [], openActions);
        const ok = sendEmail({
            to: toList.join(','),
            cc: ccList.join(','),
            subject: subject,
            htmlBody: html
        });
        return { sent: !!ok, to: toList.join(','), cc: ccList.join(',') };
    }
    catch (e) {
        return { sent: false, error: String(e && e.message ? e.message : e) };
    }
}
function getMeetingSummaryRecipients_(meeting) {
    const out = { to: [], cc: [] };
    const validate = (list) => {
        try {
            if (typeof validateRecipients === 'function')
                return validateRecipients(list) || [];
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        const arr = Array.isArray(list) ? list : (list ? [list] : []);
        return arr
            .map((v) => String(v || '').trim().toLowerCase())
            .filter((s) => s && s.indexOf('@') > 0);
    };
    const add = (target, list) => {
        const vals = validate(list);
        vals.forEach((e) => { if (target.indexOf(e) < 0)
            target.push(e); });
    };
    // Explicit overrides via System Settings
    try {
        const toSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('meetingSummaryToEmails') : null;
        if (toSetting)
            add(out.to, String(toSetting).split(','));
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    try {
        const ccSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('meetingSummaryCcEmails') : null;
        if (ccSetting)
            add(out.cc, String(ccSetting).split(','));
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    // Always include the user who completed the meeting (so they see the report)
    try {
        const user = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
        if (user)
            add(out.to, [user]);
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    // If explicit "to" is provided, we don't need to add defaults (aside from current user above).
    const hasExplicitTo = out.to.length > 0 && (() => {
        try {
            const toSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('meetingSummaryToEmails') : null;
            return !!(toSetting && String(toSetting).trim());
        }
        catch (e) {
            return false;
        }
    })();
    if (!hasExplicitTo) {
        // CONFIG distribution list (if present)
        try {
            const list = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.EMAIL && Array.isArray(CONFIG.EMAIL.DISTRIBUTION_LIST))
                ? CONFIG.EMAIL.DISTRIBUTION_LIST
                : [];
            if (list && list.length)
                add(out.to, list);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // Admin/Manager lists (System Settings + static allowlists)
        try {
            const adminSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('adminEmails') : null;
            if (adminSetting)
                add(out.to, String(adminSetting).split(','));
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            const mgrSetting = (typeof getSystemSetting === 'function') ? getSystemSetting('managerEmails') : null;
            if (mgrSetting)
                add(out.to, String(mgrSetting).split(','));
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            if (typeof ADMIN_USERS !== 'undefined' && Array.isArray(ADMIN_USERS))
                add(out.to, ADMIN_USERS);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            if (typeof MANAGER_USERS !== 'undefined' && Array.isArray(MANAGER_USERS))
                add(out.to, MANAGER_USERS);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.ADMIN_USERS))
                add(out.to, CONFIG.ADMIN_USERS);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.MANAGER_USERS))
                add(out.to, CONFIG.MANAGER_USERS);
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // Zone leads (per-zone setting)
        try {
            const zone = meeting && meeting.zone ? String(meeting.zone) : '';
            if (zone) {
                const key = `${zone.toLowerCase()}ZoneLeadEmails`;
                const zoneSetting = (typeof getSystemSetting === 'function') ? getSystemSetting(key) : null;
                if (zoneSetting)
                    add(out.to, String(zoneSetting).split(','));
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    }
    // Enforce max recipients per email if configured
    try {
        const max = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.EMAIL && (CONFIG.EMAIL.maxRecipientsPerEmail || CONFIG.EMAIL.MAX_RECIPIENTS_PER_EMAIL))
            ? Number(CONFIG.EMAIL.maxRecipientsPerEmail || CONFIG.EMAIL.MAX_RECIPIENTS_PER_EMAIL)
            : 50;
        if (max && out.to.length > max)
            out.to = out.to.slice(0, max);
    }
    catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
    return out;
}

/**
 * Email meeting minutes from the client-side preview.
 * Called by MeetingForm.html via google.script.run.emailMeetingMinutesClient_(meetingId, minutesText).
 */
function emailMeetingMinutesClient_(meetingId, minutesText) {
    try {
        if (!meetingId || !minutesText) {
            return { success: false, error: 'Missing meeting ID or minutes text.' };
        }
        // Determine recipients from the meeting record
        let recipients = [];
        try {
            const meeting = (typeof getMeeting === 'function') ? getMeeting(meetingId) : null;
            if (meeting) {
                const attendeeEmails = resolveEmailRecipients_(meeting);
                recipients = attendeeEmails && attendeeEmails.to ? attendeeEmails.to : [];
            }
        }
        catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        // Fallback: use the active user's email
        if (!recipients || recipients.length === 0) {
            try {
                const userEmail = Session.getActiveUser().getEmail();
                if (userEmail)
                    recipients = [userEmail];
            }
            catch (e) { Logger.log('WARN: MeetingManagement — ' + (e && e.message || e)); }
        }
        if (!recipients || recipients.length === 0) {
            return { success: false, error: 'No email recipients found. Check attendee configuration.' };
        }
        const subject = 'Meeting Minutes: ' + String(meetingId);
        const body = String(minutesText);
        const htmlBody = (body || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
        const sent = (typeof sendEmail === 'function') && sendEmail({
            to: recipients.join(','),
            subject: subject,
            htmlBody: htmlBody || body
        });
        if (!sent) {
            return { success: false, error: 'Email send failed (check EmailTemplates / feature flags)' };
        }
        return { success: true, emailTo: recipients.join(', ') };
    }
    catch (e) {
        return { success: false, error: e && e.message ? e.message : String(e) };
    }
}
