/**
 * ============================================================================
 * SCHEMA.GS - DATA SCHEMA & VALIDATION MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Defines all data structures, column mappings, and validation rules
 * for the multi-plant tracking system.
 *
 * @version 2.0.0
 * @requires Config.gs
 * ============================================================================
 */
// ============================================================================
// COLUMN INDEX CONSTANTS
// ============================================================================
const SCHEMA = {
    // ==========================================================================
    // ACTION TRACKER COLUMNS (17 columns, 0-indexed) - slim main tracker
    // ==========================================================================
    ACTION_TRACKER: {
        ACTION_ID: 0, // A: Action ID
        PLANT: 1, // B: Plant
        ZONE: 2, // C: Zone
        SYSTEM_TAG: 3, // D: System Tag
        CATEGORY: 4, // E: Category
        ISSUE_DESCRIPTION: 5, // F: Issue Description
        IMMEDIATE_ACTION: 6, // G: Immediate Action
        CORRECTIVE_ACTION: 7, // H: Corrective Action
        RESPONSIBLE: 8, // I: Responsible
        PRIORITY: 9, // J: Priority
        TARGET_DATE: 10, // K: Target Date
        STATUS: 11, // L: Status
        DAYS_OPEN: 12, // M: Days Open
        ROCC_SUPPORT: 13, // N: ROCC Support
        OPERATOR_NOTES: 14, // O: Operator Notes
        ENGINEERING_NOTES: 15, // P: Engineering Notes
        ROCC_STATUS: 16 // Q: ROCC Status
    },
    // ==========================================================================
    // MEETING LOG COLUMNS (Option B, 0-indexed) - aligned to canonical header order
    // ==========================================================================
    MEETING_LOG: {
        MEETING_ID: 0, // A: Meeting ID (BOZR-BW25324)
        MEETING_DATE: 1, // B: Meeting Date
        PLANT: 2, // C: Plant
        ZONE: 3, // D: Zone
        MEETING_TYPE: 4, // E: Meeting Type (BW/EM/TR/QR)
        ATTENDEES: 5, // F: Attendees (comma-separated)
        NO_ATTENDEES: 6, // G: No Attendees (Yes/blank)
        AGENDA_TOPICS: 7, // H: Agenda Topics
        ISSUES_RESOLVED: 8, // I: Issues Resolved
        ISSUES_UPDATED: 9, // J: Issues Updated
        ISSUES_OPENED: 10, // K: Issues Opened
        TOTAL_ISSUES: 11, // L: Total Issues
        ACTION_ITEMS: 12, // M: Action Items (comma-separated Action IDs)
        PREV_MEETING_ID: 13, // N: Previous Meeting ID
        PREV_MEETING_SUMMARY: 14, // O: Previous Meeting Summary
        SAFETY_MOMENT: 15, // P: Safety Moment
        NOTES: 16, // Q: Notes
        OUTAGE_TAR_PLANNING: 17, // R: Outage/TAR Planning
        CREATED_BY: 18, // S: Created By
        CREATED_DATE: 19, // T: Created Date
        LAST_MODIFIED: 20 // U: Last Modified
    },
    // ==========================================================================
    // REFERENCE DATA COLUMNS (6 columns) - For cascading dropdowns
    // ==========================================================================
    REFERENCE_DATA: {
        TYPE: 0, // A: Responsibility Type (ROCC, SIO Process Engineer, etc.)
        NAME: 1, // B: Name
        EMAIL: 2, // C: Email
        ZONE: 3, // D: Zone (East/Central/South/West/All)
        PLANT: 4, // E: Plant (optional)
        ACTIVE: 5 // F: Active (Yes/No)
    },
    // ==========================================================================
    // DASHBOARD METRICS COLUMNS
    // ==========================================================================
    DASHBOARD: {
        METRIC_NAME: 0, // A: Metric Name
        CURRENT_VALUE: 1, // B: Current Value
        TARGET: 2, // C: Target
        STATUS: 3, // D: Status (On Track/At Risk/Off Track)
        TREND: 4, // E: Trend (Up/Down/Flat)
        LAST_UPDATED: 5 // F: Last Updated
    },
    // ==========================================================================
    // ZONE TRACKER COLUMNS (55 columns, 1-indexed for DataValidation compatibility)
    // Indices must match HEADERS.ZONE_TRACKER array positions (1-based)
    // ==========================================================================
    ZONE_TRACKER_COLUMNS: {
        ACTION_ID: { index: 1, name: 'Action ID' },
        DATE_ENTERED: { index: 2, name: 'Date Entered' },
        ENTERED_BY: { index: 3, name: 'Entered By' },
        PLANT: { index: 4, name: 'Plant' },
        ZONE: { index: 5, name: 'Zone' },
        SYSTEM_TAG: { index: 6, name: 'System Tag' },
        EQUIPMENT_TYPE: { index: 7, name: 'Equipment Type' },
        CATEGORY: { index: 8, name: 'Category' },
        SUB_CATEGORY: { index: 9, name: 'Sub-Category' },
        PRODUCTION_IMPACT: { index: 10, name: 'Production Impact' },
        ISSUE_DESCRIPTION: { index: 11, name: 'Issue Description' },
        IMMEDIATE_ACTION: { index: 12, name: 'Immediate Action' },
        CORRECTIVE_ACTION: { index: 13, name: 'Corrective Action' },
        RESPONSIBLE: { index: 14, name: 'Responsible' },
        PRIORITY: { index: 15, name: 'Priority' },
        TARGET_DATE: { index: 16, name: 'Target Date' },
        STATUS: { index: 17, name: 'Status' },
        PERCENT_COMPLETE: { index: 18, name: '% Complete' },
        COMPLETION_DATE: { index: 19, name: 'Completion Date' },
        WO_NUMBER: { index: 20, name: 'WO Number' },
        WO_STATUS: { index: 21, name: 'WO Status' },
        WO_FOLLOWUP_DATE: { index: 22, name: 'WO Follow-up Date' },
        MOC_SAP_NUMBER: { index: 23, name: 'MOC SAP#' },
        MOC_STATUS: { index: 24, name: 'MOC Status' },
        MOC_FOLLOWUP_DATE: { index: 25, name: 'MOC Follow-up Date' },
        ROOT_CAUSE: { index: 26, name: 'Root Cause' },
        ACTUAL_COST: { index: 27, name: 'Actual Cost' },
        LESSONS_LEARNED: { index: 28, name: 'Lessons Learned' },
        DAYS_OPEN: { index: 29, name: 'Days Open' },
        OVERDUE_FLAG: { index: 30, name: 'Overdue Flag' },
        NOTES: { index: 31, name: 'Notes' },
        DATE_MODIFIED: { index: 32, name: 'Date Modified' },
        MOC_LINK: { index: 33, name: 'MOC Link' },
        RCA_REQUIRED: { index: 34, name: 'RCA Required' },
        RCA_TYPE: { index: 35, name: 'RCA Type' },
        CONTRIBUTING_FACTORS: { index: 36, name: 'Contributing Factors' },
        ROCC_SUPPORT: { index: 37, name: 'ROCC Support' },
        SUPPORT_NEEDED: { index: 38, name: 'Support Needed' },
        OPERATOR_NOTES: { index: 39, name: 'Operator Notes' },
        ENGINEERING_NOTES: { index: 40, name: 'Engineering Notes' },
        ROCC_MGMT_COMMENTS: { index: 41, name: 'ROCC Mgmt Comments' },
        ROCC_UPDATES: { index: 42, name: 'ROCC Updates' },
        ROCC_STATUS: { index: 43, name: 'ROCC Status' },
        ESTIMATED_COST: { index: 44, name: 'Estimated Cost' },
        COST_BENEFIT: { index: 45, name: 'Cost Benefit' },
        DOWNTIME_HOURS: { index: 46, name: 'Downtime Hours' },
        PRODUCTION_LOSS: { index: 47, name: 'Production Loss' },
        TIMELINE_HISTORY: { index: 48, name: 'Timeline/History' },
        RELATED_ISSUES: { index: 49, name: 'Related Issues' },
        ESCALATION_LEVEL: { index: 50, name: 'Escalation Level' },
        PRODUCTION_RISK: { index: 51, name: 'Production Risk' },
        MEETING_DATE: { index: 52, name: 'Meeting Date' },
        PREVENTIVE_ACTION: { index: 53, name: 'Preventive Action' },
        CLOSED_DATE: { index: 54, name: 'Closed Date' },
        REMARKS: { index: 55, name: 'Remarks' }
    },
    // ==========================================================================
    // MAIN TRACKER COLUMNS (16 columns, 1-indexed for DataValidation compatibility)
    // ==========================================================================
    MAIN_TRACKER_COLUMNS: {
        ACTION_ID: { index: 1, name: 'Action ID' },
        PLANT: { index: 2, name: 'Plant' },
        ZONE: { index: 3, name: 'Zone' },
        SYSTEM_TAG: { index: 4, name: 'System Tag' },
        CATEGORY: { index: 5, name: 'Category' },
        ISSUE_DESCRIPTION: { index: 6, name: 'Issue Description' },
        IMMEDIATE_ACTION: { index: 7, name: 'Immediate Action' },
        CORRECTIVE_ACTION: { index: 8, name: 'Corrective Action' },
        RESPONSIBLE: { index: 9, name: 'Responsible' },
        PRIORITY: { index: 10, name: 'Priority' },
        TARGET_DATE: { index: 11, name: 'Target Date' },
        STATUS: { index: 12, name: 'Status' },
        DAYS_OPEN: { index: 13, name: 'Days Open' },
        ROCC_SUPPORT: { index: 14, name: 'ROCC Support' },
        ROCC_NOTES: { index: 15, name: 'ROCC Notes' },
        ROCC_STATUS: { index: 16, name: 'ROCC Status' }
    },
    // ==========================================================================
    // RCA TRACKER COLUMNS (30 columns) - Root Cause Analysis records
    // ==========================================================================
    RCA_TRACKER: {
        RCA_ID: 0, // A: RCA ID (RCA-E-BOZR-25-0001)
        ACTION_ID: 1, // B: Linked Action ID
        PLANT: 2, // C: Plant
        ZONE: 3, // D: Zone
        INVESTIGATION_DATE: 4, // E: Investigation Date
        LEAD_INVESTIGATOR: 5, // F: Lead Investigator
        INVESTIGATION_TEAM: 6, // G: Investigation Team
        EVENT_DESCRIPTION: 7, // H: Event Description
        EVENT_DATETIME: 8, // I: Event Date/Time
        EVENT_DURATION: 9, // J: Event Duration
        PRODUCTION_IMPACT: 10, // K: Production Impact
        SAFETY_IMPACT: 11, // L: Safety Impact
        WHY_1: 12, // M: Why 1
        WHY_2: 13, // N: Why 2
        WHY_3: 14, // O: Why 3
        WHY_4: 15, // P: Why 4
        WHY_5: 16, // Q: Why 5
        ROOT_CAUSE_CATEGORY: 17, // R: Root Cause Category
        ROOT_CAUSE_SUBCAT: 18, // S: Root Cause Subcategory
        ROOT_CAUSE_STATEMENT: 19, // T: Root Cause Statement
        CONTRIBUTING_FACTORS: 20, // U: Contributing Factors (JSON array)
        CORRECTIVE_ACTIONS: 21, // V: Corrective Actions (JSON array)
        RCA_STATUS: 22, // W: RCA Status (Draft/Review/Approved/Closed)
        DUE_DATE: 23, // X: Due Date
        REVIEWED_BY: 24, // Y: Reviewed By
        REVIEW_DATE: 25, // Z: Review Date
        LESSONS_LEARNED: 26, // AA: Lessons Learned
        NOTES: 27, // AB: Notes
        CREATED_DATE: 28, // AC: Created Date
        LAST_MODIFIED: 29 // AD: Last Modified
    }
};
// ============================================================================
// COLUMN HEADERS
// ============================================================================
const HEADERS = {
    ACTION_TRACKER: [
        'Action ID',
        'Plant',
        'Zone',
        'System Tag',
        'Category',
        'Issue Description',
        'Immediate Action',
        'Corrective Action',
        'Responsible',
        'Priority',
        'Target Date',
        'Status',
        'Days Open',
        'ROCC Support',
        'Operator Notes',
        'Engineering Notes',
        'ROCC Status'
    ],
    /**
     * Zone Tracker headers (full data entry schema - 52 columns).
     *
     * IMPORTANT:
     * - These must include every field captured by the Full Entry form.
     * - Zone Dashboards mirror the Zone Tracker header width, so this effectively controls
     *   what engineers see on the Zone Dashboards.
     * - We keep this separate from the slim Action Tracker schema.
     */
    ZONE_TRACKER: [
        // Identification / audit (1-3)
        'Action ID',
        'Date Entered',
        'Entered By',
        // Location (4-7)
        'Plant',
        'Zone',
        'System Tag',
        'Equipment Type',
        // Classification (8-10)
        'Category',
        'Sub-Category',
        'Production Impact',
        // Description / actions (11-13)
        'Issue Description',
        'Immediate Action',
        'Corrective Action',
        // Ownership / tracking (14-19)
        'Responsible',
        'Priority',
        'Target Date',
        'Status',
        '% Complete',
        'Completion Date',
        // Work order (20-22)
        'WO Number',
        'WO Status',
        'WO Follow-up Date',
        // MOC (23-25)
        'MOC SAP#',
        'MOC Status',
        'MOC Follow-up Date',
        // RCA / closeout (26-28)
        'Root Cause',
        'Actual Cost',
        'Lessons Learned',
        // Calculated / flags (29-30)
        'Days Open',
        'Overdue Flag',
        // Notes / timestamps (31-32)
        'Notes',
        'Date Modified',
        // Extended fields (33-55)
        'MOC Link',
        'RCA Required',
        'RCA Type',
        'Contributing Factors',
        'ROCC Support',
        'Support Needed',
        'Operator Notes',
        'Engineering Notes',
        'ROCC Mgmt Comments',
        'ROCC Updates',
        'ROCC Status',
        'Estimated Cost',
        'Cost Benefit',
        'Downtime Hours',
        'Production Loss',
        'Timeline/History',
        'Related Issues',
        'Escalation Level',
        'Production Risk',
        'Meeting Date',
        'Preventive Action',
        'Closed Date',
        'Remarks'
    ],
    MEETING_LOG: [
        'Meeting ID',
        'Meeting Date',
        'Plant',
        'Zone',
        'Meeting Type',
        'Attendees',
        'No Attendees',
        'Agenda Topics',
        'Issues Resolved',
        'Issues Updated',
        'Issues Opened',
        'Total Issues',
        'Action Items',
        'Previous Meeting ID',
        'Previous Meeting Summary',
        'Safety Moment',
        'Notes',
        'Outage/TAR Planning',
        'Created By',
        'Created Date',
        'Last Modified'
    ],
    REFERENCE_DATA: [
        'Responsibility Type',
        'Name',
        'Email',
        'Zone',
        'Plant',
        'Active'
    ],
    DASHBOARD: [
        'Metric Name',
        'Current Value',
        'Target',
        'Status',
        'Trend',
        'Last Updated'
    ],
    RCA_TRACKER: [
        'RCA ID',
        'Action ID',
        'Plant',
        'Zone',
        'Investigation Date',
        'Lead Investigator',
        'Investigation Team',
        'Event Description',
        'Event DateTime',
        'Event Duration',
        'Production Impact',
        'Safety Impact',
        'Why 1',
        'Why 2',
        'Why 3',
        'Why 4',
        'Why 5',
        'Root Cause Category',
        'Root Cause Subcategory',
        'Root Cause Statement',
        'Contributing Factors',
        'Corrective Actions',
        'RCA Status',
        'Due Date',
        'Reviewed By',
        'Review Date',
        'Lessons Learned',
        'Notes',
        'Created Date',
        'Last Modified'
    ]
};
// ============================================================================
// ESSENTIAL FIELDS (Phase 1 - Core fields for Quick Entry)
// ============================================================================
const ESSENTIAL_FIELDS = {
    indices: [
        SCHEMA.ACTION_TRACKER.PLANT,
        SCHEMA.ACTION_TRACKER.SYSTEM_TAG,
        SCHEMA.ACTION_TRACKER.CATEGORY,
        SCHEMA.ACTION_TRACKER.PRODUCTION_IMPACT,
        SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION,
        SCHEMA.ACTION_TRACKER.IMMEDIATE_ACTION,
        SCHEMA.ACTION_TRACKER.RESPONSIBILITY_TYPE,
        SCHEMA.ACTION_TRACKER.RESPONSIBLE,
        SCHEMA.ACTION_TRACKER.TARGET_DATE,
        SCHEMA.ACTION_TRACKER.PRODUCTION_RISK
    ],
    names: [
        'Plant',
        'System Tag',
        'Category',
        'Production Impact',
        'Issue Description',
        'Immediate Action',
        'Responsibility Type',
        'Responsible',
        'Target Date',
        'Production Risk'
    ]
};
// ============================================================================
// VALIDATION RULES
// ============================================================================
const VALIDATION = {
    // Required fields (must have value)
    REQUIRED_FIELDS: [
        'Plant',
        'Category',
        'Issue Description',
        'Responsibility Type',
        'Responsible',
        'Target Date'
    ],
    // Dropdown field options
    DROPDOWNS: {
        PLANT: [], // Populated from CONFIG at runtime
        ZONE: ['East', 'Central', 'South', 'West'],
        CATEGORY: [], // Populated from CONFIG at runtime
        PRODUCTION_IMPACT: ['None', 'Minor', 'Major', 'Critical'],
        PRODUCTION_RISK: ['Low', 'Medium', 'High', 'Critical'],
        RESPONSIBILITY_TYPE: ['ROCC', 'SIO Process Engineer', 'Zone Engineer', 'AFF', 'Controls', 'Maintenance/Reliability'],
        STATUS: ['Open', 'In Progress', 'Pending Review', 'On Hold', 'Closed', 'Cancelled'],
        MOC_REQUIRED: ['Yes', 'No', 'TBD'],
        WO_REQUIRED: ['No', 'Yes - Will Create', 'Yes - Exists'],
        ROCC_SUPPORT: ['Yes', 'No'],
        ROCC_REQUEST_TYPE: ['Technical Support', 'Resource Allocation', 'Priority Decision', 'Escalation', 'Other'],
        MEETING_TYPE: ['BW', 'EM', 'TR', 'QR']
    },
    // Field validation patterns
    PATTERNS: {
        // Action IDs: BOZR-BW25011-0002 (current) or legacy E-BOZR-25-0001
        ACTION_ID: /^(?:[A-Z]{4}-[A-Z0-9]{2,10}\d{5}-\d{4}|[A-Z]-[A-Z]{4}-\d{2}-\d{4})$/,
        // Meeting IDs: BOZR-BW25324 or BOZR-BW25324-2
        MEETING_ID: /^[A-Z]{4}-[A-Z]{2}\d{5}(-\d+)?$/,
        WORK_ORDER: /^[A-Z]{4}-\d{4}-\d{6}$/, // BOZR-2025-001234
        MOC_NUMBER: /^MOC-\d{4}-\d{4}$/, // MOC-2025-0001
        EMAIL: /^[^\s@]+@[^\s@]+\.[^\s@]+$/,
        SYSTEM_TAG: /^[A-Z0-9-]{3,20}$/ // Alphanumeric with dashes
    },
    // Field length limits
    LENGTHS: {
        SYSTEM_TAG: { min: 3, max: 20 },
        ISSUE_DESCRIPTION: { min: 10, max: 2000 },
        IMMEDIATE_ACTION: { min: 5, max: 1000 },
        ROOT_CAUSE: { min: 0, max: 1000 },
        PREVENTIVE_ACTION: { min: 0, max: 1000 },
        NOTES: { min: 0, max: 2000 }
    }
};
// ============================================================================
// VALIDATION FUNCTIONS
// ============================================================================
/**
 * Validate a single field value
 * @param {string} fieldName - Name of the field
 * @param {*} value - Value to validate
 * @return {Object} Validation result { valid: boolean, error: string }
 */
function validateSchemaField_(fieldName, value) {
    const result = { valid: true, error: null };
    // Check required fields
    if (VALIDATION.REQUIRED_FIELDS.includes(fieldName)) {
        if (!value || (typeof value === 'string' && value.trim() === '')) {
            result.valid = false;
            result.error = `${fieldName} is required`;
            return result;
        }
    }
    // Skip further validation if empty and not required
    if (!value || value === '')
        return result;
    // Pattern validation
    switch (fieldName) {
        case 'Action ID':
            if (!VALIDATION.PATTERNS.ACTION_ID.test(value)) {
                result.valid = false;
                result.error = 'Invalid Action ID format (expected: BOZR-BW25011-0002 or E-BOZR-25-0001)';
            }
            break;
        case 'Meeting ID':
            if (!VALIDATION.PATTERNS.MEETING_ID.test(value)) {
                result.valid = false;
                result.error = 'Invalid Meeting ID format (expected: BOZR-BW25324 or BOZR-BW25324-2)';
            }
            break;
        case 'Work Order':
            if (isFeatureEnabled('WORK_ORDER_LINKING') && value) {
                if (!VALIDATION.PATTERNS.WORK_ORDER.test(value)) {
                    result.valid = false;
                    result.error = 'Invalid Work Order format (expected: BOZR-2025-001234)';
                }
            }
            break;
        case 'MOC Number':
            if (value && !VALIDATION.PATTERNS.MOC_NUMBER.test(value)) {
                result.valid = false;
                result.error = 'Invalid MOC Number format (expected: MOC-2025-0001)';
            }
            break;
        case 'Plant':
            if (!isValidPlant(value)) {
                result.valid = false;
                result.error = `Invalid plant: ${value}`;
            }
            break;
        case 'Meeting Type':
            if (!isValidMeetingType(value)) {
                result.valid = false;
                result.error = `Invalid meeting type: ${value}`;
            }
            break;
        case 'Target Date':
            const date = new Date(value);
            if (isNaN(date.getTime())) {
                result.valid = false;
                result.error = 'Invalid date format';
            }
            break;
    }
    // Length validation
    if (VALIDATION.LENGTHS[fieldName.toUpperCase().replace(/ /g, '_')]) {
        const limits = VALIDATION.LENGTHS[fieldName.toUpperCase().replace(/ /g, '_')];
        const strValue = String(value);
        if (strValue.length < limits.min) {
            result.valid = false;
            result.error = `${fieldName} must be at least ${limits.min} characters`;
        }
        else if (strValue.length > limits.max) {
            result.valid = false;
            result.error = `${fieldName} must not exceed ${limits.max} characters`;
        }
    }
    return result;
}
/**
 * Validate an entire action record
 * @param {Object} data - Action data object
 * @return {Object} Validation result { valid: boolean, errors: Array }
 */
function validateAction(data) {
    const errors = [];
    // Validate each field
    for (let fieldName in data) {
        const result = validateSchemaField_(fieldName, data[fieldName]);
        if (!result.valid) {
            errors.push(result.error);
        }
    }
    // Cross-field validation
    if (data.mocRequired === 'Yes' && !data.mocNumber) {
        errors.push('MOC Number is required when MOC Required is Yes');
    }
    if (data.status === 'Closed' && !data.completionDate) {
        errors.push('Completion Date is required when Status is Closed');
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Validate quick entry data (10 essential fields only)
 * @param {Object} data - Quick entry data object
 * @return {Object} Validation result
 */
function validateQuickEntry(data) {
    const errors = [];
    // Check essential fields
    ESSENTIAL_FIELDS.names.forEach(fieldName => {
        const value = data[fieldName.toLowerCase().replace(/ /g, '')];
        const result = validateSchemaField_(fieldName, value);
        if (!result.valid) {
            errors.push(result.error);
        }
    });
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Validate meeting data
 * @param {Object} data - Meeting data object
 * @return {Object} Validation result
 */
function validateMeeting(data) {
    const errors = [];
    // Required meeting fields
    if (!data.plant || !isValidPlant(data.plant)) {
        errors.push('Valid plant is required');
    }
    if (!data.meetingType || !isValidMeetingType(data.meetingType)) {
        errors.push('Valid meeting type is required');
    }
    if (!data.meetingDate) {
        errors.push('Meeting date is required');
    }
    const isPlanned = !!(data && (data.planned === true || data.planning === true));
    // Allow "No Attendees" meetings (e.g., quick log when no meeting was held)
    if (!isPlanned && !(data && data.noAttendees === true) && (!data.attendees || data.attendees.length === 0)) {
        errors.push('At least one attendee is required (or mark No Attendees)');
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
// ============================================================================
// DATA TRANSFORMATION FUNCTIONS
// ============================================================================
/**
 * Compute days open from action ID date component
 * Extracts the YYDDD date portion and calculates days since that date
 * @private
 * @param {string} actionId - Action ID in format PLANT-TYPEYYDDD-SEQ
 * @return {number|string} Days open or empty string if unable to compute
 */
function computeDaysOpenFromActionId_(actionId) {
    try {
        if (!actionId || typeof parseActionId !== 'function')
            return '';
        const parsed = parseActionId(actionId);
        if (!parsed || parsed.format !== 'PLANT_TYPE_YYDDD_SEQ')
            return '';
        const fullYearNum = parseInt(parsed.fullYear, 10);
        const dayOfYear = Number(parsed.dayOfYear);
        if (!fullYearNum || !dayOfYear || dayOfYear < 1)
            return '';
        const start = new Date(fullYearNum, 0);
        start.setHours(0, 0, 0, 0);
        start.setDate(dayOfYear);
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const diffMs = today.getTime() - start.getTime();
        const days = Math.floor(diffMs / (1000 * 60 * 60 * 24));
        return days >= 0 ? days : 0;
    }
    catch (e) {
        return '';
    }
}
/**
 * Convert row array to action object
 * Updated for 31-column schema
 * @param {Array} row - Sheet row array
 * @return {Object} Action object
 */
function rowToAction(row) {
    const rawDaysOpen = row[SCHEMA.ACTION_TRACKER.DAYS_OPEN];
    const daysOpen = (typeof rawDaysOpen === 'number' && !isNaN(rawDaysOpen)) ? rawDaysOpen :
        (rawDaysOpen !== null && rawDaysOpen !== undefined && String(rawDaysOpen).trim() !== '' && !isNaN(Number(rawDaysOpen))) ? Number(rawDaysOpen) :
            computeDaysOpenFromActionId_(row[SCHEMA.ACTION_TRACKER.ACTION_ID]);
    return {
        actionId: row[SCHEMA.ACTION_TRACKER.ACTION_ID],
        plant: row[SCHEMA.ACTION_TRACKER.PLANT],
        zone: row[SCHEMA.ACTION_TRACKER.ZONE],
        systemTag: row[SCHEMA.ACTION_TRACKER.SYSTEM_TAG],
        category: row[SCHEMA.ACTION_TRACKER.CATEGORY],
        issueDescription: row[SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION],
        immediateAction: row[SCHEMA.ACTION_TRACKER.IMMEDIATE_ACTION],
        correctiveAction: row[SCHEMA.ACTION_TRACKER.CORRECTIVE_ACTION],
        responsible: row[SCHEMA.ACTION_TRACKER.RESPONSIBLE],
        targetDate: row[SCHEMA.ACTION_TRACKER.TARGET_DATE],
        status: row[SCHEMA.ACTION_TRACKER.STATUS],
        priority: row[SCHEMA.ACTION_TRACKER.PRIORITY],
        daysOpen,
        roccSupport: row[SCHEMA.ACTION_TRACKER.ROCC_SUPPORT],
        roccNotes: row[SCHEMA.ACTION_TRACKER.ROCC_NOTES],
        roccStatus: row[SCHEMA.ACTION_TRACKER.ROCC_STATUS],
        // Compatibility aliases for older modules:
        productionRisk: row[SCHEMA.ACTION_TRACKER.PRIORITY],
        productionImpact: '',
        meetingId: '',
        meetingDate: '',
        notes: ''
    };
}
/**
 * Convert action object to row array
 * Updated for 31-column schema
 * @param {Object} action - Action object
 * @return {Array} Sheet row array
 */
function actionToRow(action) {
    const row = new Array(HEADERS.ACTION_TRACKER.length).fill('');
    row[SCHEMA.ACTION_TRACKER.ACTION_ID] = action.actionId || '';
    row[SCHEMA.ACTION_TRACKER.PLANT] = action.plant || '';
    row[SCHEMA.ACTION_TRACKER.ZONE] = action.zone || getZoneForPlant(action.plant);
    row[SCHEMA.ACTION_TRACKER.SYSTEM_TAG] = action.systemTag || '';
    row[SCHEMA.ACTION_TRACKER.CATEGORY] = action.category || '';
    row[SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION] = action.issueDescription || '';
    row[SCHEMA.ACTION_TRACKER.IMMEDIATE_ACTION] = action.immediateAction || '';
    row[SCHEMA.ACTION_TRACKER.CORRECTIVE_ACTION] = action.correctiveAction || action.recommendedAction || '';
    row[SCHEMA.ACTION_TRACKER.RESPONSIBLE] = action.responsible || '';
    row[SCHEMA.ACTION_TRACKER.TARGET_DATE] = action.targetDate || '';
    row[SCHEMA.ACTION_TRACKER.STATUS] = action.status || 'Open';
    row[SCHEMA.ACTION_TRACKER.PRIORITY] = action.priority || action.productionRisk || '';
    row[SCHEMA.ACTION_TRACKER.DAYS_OPEN] =
        (action.daysOpen !== null && action.daysOpen !== undefined && String(action.daysOpen).trim() !== '') ? action.daysOpen : computeDaysOpenFromActionId_(action.actionId);
    row[SCHEMA.ACTION_TRACKER.ROCC_SUPPORT] = action.roccSupport || '';
    row[SCHEMA.ACTION_TRACKER.ROCC_NOTES] = action.roccNotes || '';
    row[SCHEMA.ACTION_TRACKER.ROCC_STATUS] = action.roccStatus || '';
    return row;
}
/**
 * Convert row array to meeting object
 * @param {Array} row - Sheet row array
 * @return {Object} Meeting object
 */
function rowToMeeting(row) {
    return {
        meetingId: row[SCHEMA.MEETING_LOG.MEETING_ID],
        meetingDate: row[SCHEMA.MEETING_LOG.MEETING_DATE],
        plant: row[SCHEMA.MEETING_LOG.PLANT],
        zone: row[SCHEMA.MEETING_LOG.ZONE],
        meetingType: row[SCHEMA.MEETING_LOG.MEETING_TYPE],
        attendees: row[SCHEMA.MEETING_LOG.ATTENDEES],
        noAttendees: row[SCHEMA.MEETING_LOG.NO_ATTENDEES] === 'Yes',
        agendaTopics: row[SCHEMA.MEETING_LOG.AGENDA_TOPICS],
        issuesResolved: row[SCHEMA.MEETING_LOG.ISSUES_RESOLVED] || 0,
        issuesUpdated: row[SCHEMA.MEETING_LOG.ISSUES_UPDATED] || 0,
        issuesOpened: row[SCHEMA.MEETING_LOG.ISSUES_OPENED] || 0,
        totalIssues: row[SCHEMA.MEETING_LOG.TOTAL_ISSUES] || 0,
        actionItems: row[SCHEMA.MEETING_LOG.ACTION_ITEMS] || '',
        prevMeetingId: row[SCHEMA.MEETING_LOG.PREV_MEETING_ID] || '',
        prevMeetingSummary: row[SCHEMA.MEETING_LOG.PREV_MEETING_SUMMARY] || '',
        safetyMoment: row[SCHEMA.MEETING_LOG.SAFETY_MOMENT] || '',
        notes: row[SCHEMA.MEETING_LOG.NOTES] || '',
        outageTarPlanning: row[SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING] || '',
        createdBy: row[SCHEMA.MEETING_LOG.CREATED_BY],
        createdDate: row[SCHEMA.MEETING_LOG.CREATED_DATE],
        lastModified: row[SCHEMA.MEETING_LOG.LAST_MODIFIED]
    };
}
/**
 * Convert meeting object to row array
 * @param {Object} meeting - Meeting object
 * @return {Array} Sheet row array
 */
function meetingToRow(meeting) {
    const row = new Array(HEADERS.MEETING_LOG.length).fill('');
    row[SCHEMA.MEETING_LOG.MEETING_ID] = meeting.meetingId || '';
    row[SCHEMA.MEETING_LOG.MEETING_DATE] = meeting.meetingDate || new Date();
    row[SCHEMA.MEETING_LOG.PLANT] = meeting.plant || '';
    row[SCHEMA.MEETING_LOG.ZONE] = meeting.zone || getZoneForPlant(meeting.plant);
    row[SCHEMA.MEETING_LOG.MEETING_TYPE] = meeting.meetingType || 'BW';
    row[SCHEMA.MEETING_LOG.ATTENDEES] = Array.isArray(meeting.attendees)
        ? meeting.attendees.join(', ')
        : meeting.attendees || '';
    row[SCHEMA.MEETING_LOG.NO_ATTENDEES] = meeting.noAttendees ? 'Yes' : '';
    row[SCHEMA.MEETING_LOG.AGENDA_TOPICS] = meeting.agendaTopics || '';
    row[SCHEMA.MEETING_LOG.ISSUES_RESOLVED] = meeting.issuesResolved || 0;
    row[SCHEMA.MEETING_LOG.ISSUES_UPDATED] = meeting.issuesUpdated || 0;
    row[SCHEMA.MEETING_LOG.ISSUES_OPENED] = meeting.issuesOpened || 0;
    row[SCHEMA.MEETING_LOG.TOTAL_ISSUES] = meeting.totalIssues || 0;
    row[SCHEMA.MEETING_LOG.ACTION_ITEMS] = meeting.actionItems || '';
    row[SCHEMA.MEETING_LOG.PREV_MEETING_ID] = meeting.prevMeetingId || '';
    row[SCHEMA.MEETING_LOG.PREV_MEETING_SUMMARY] = meeting.prevMeetingSummary || '';
    row[SCHEMA.MEETING_LOG.SAFETY_MOMENT] = meeting.safetyMoment || '';
    row[SCHEMA.MEETING_LOG.NOTES] = meeting.notes || '';
    // Format TAR/Outage planning from JSON to readable text
    row[SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING] = formatOutageTarPlanningForSheet_(meeting.outageTarPlanning);
    row[SCHEMA.MEETING_LOG.CREATED_BY] = meeting.createdBy || Session.getActiveUser().getEmail();
    row[SCHEMA.MEETING_LOG.CREATED_DATE] = meeting.createdDate || new Date();
    row[SCHEMA.MEETING_LOG.LAST_MODIFIED] = new Date();
    return row;
}
// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Format TAR/Outage planning JSON to human-readable text for spreadsheet storage.
 * Converts structured JSON like {"version":1,"tarPlans":[...]} to readable text.
 *
 * @param {string|Object} input - JSON string or object containing TAR plans
 * @return {string} Human-readable formatted text
 */
function formatOutageTarPlanningForSheet_(input) {
    if (!input) return '';

    // If already plain text (not JSON), return as-is
    const str = typeof input === 'string' ? input.trim() : '';
    if (typeof input === 'string' && !str.startsWith('{') && !str.startsWith('[')) {
        return str;
    }

    try {
        const parsed = typeof input === 'string' ? JSON.parse(input) : input;
        const plans = Array.isArray(parsed) ? parsed :
            (parsed && Array.isArray(parsed.tarPlans) ? parsed.tarPlans : null);

        if (!plans || plans.length === 0) return '';

        // Format each plan to readable text
        const lines = plans.map((plan, idx) => {
            const parts = [];

            // Type and name
            const typeLabel = plan.type === 'TAR' ? 'TAR' : (plan.type === 'OUTAGE' ? 'Outage' : plan.type || 'Plan');
            parts.push(`${idx + 1}) ${typeLabel}: ${plan.name || 'Unnamed'}`);

            // Dates
            if (plan.start || plan.end) {
                const startStr = plan.start ? formatDateForDisplay_(plan.start) : '?';
                const endStr = plan.end ? formatDateForDisplay_(plan.end) : '?';
                parts.push(`   Dates: ${startStr} to ${endStr}`);
            }

            // Linked action IDs
            if (plan.actionIds && plan.actionIds.length > 0) {
                parts.push(`   Actions: ${plan.actionIds.join(', ')}`);
            }

            // Notes
            if (plan.notes && plan.notes.trim()) {
                parts.push(`   Notes: ${plan.notes.trim()}`);
            }

            return parts.join('\n');
        });

        return lines.join('\n\n');
    } catch (e) {
        // If parsing fails, return original string
        return str || String(input || '');
    }
}

/**
 * Format a date string or Date object to mm/dd/yyyy for display
 * @param {string|Date} dateVal - Date value
 * @return {string} Formatted date string
 */
function formatDateForDisplay_(dateVal) {
    if (!dateVal) return '';
    try {
        const d = dateVal instanceof Date ? dateVal : new Date(dateVal);
        if (isNaN(d.getTime())) return String(dateVal);
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        const dd = String(d.getDate()).padStart(2, '0');
        const yyyy = d.getFullYear();
        return `${mm}/${dd}/${yyyy}`;
    } catch (e) {
        return String(dateVal);
    }
}

/**
 * Get column letter from index (0-indexed)
 * @param {number} index - Column index
 * @return {string} Column letter (A, B, ..., Z, AA, ...)
 */
function getColumnLetter(index) {
    let letter = '';
    while (index >= 0) {
        letter = String.fromCharCode((index % 26) + 65) + letter;
        index = Math.floor(index / 26) - 1;
    }
    return letter;
}
/**
 * Get column index from header name
 * @param {string} sheetType - Sheet type (ACTION_TRACKER, MEETING_LOG, etc.)
 * @param {string} headerName - Header name
 * @return {number} Column index or -1 if not found
 */
function getColumnIndex(sheetType, headerName) {
    const headers = HEADERS[sheetType];
    return headers ? headers.indexOf(headerName) : -1;
}
/**
 * Initialize validation dropdowns with CONFIG values
 */
function initializeValidation() {
    VALIDATION.DROPDOWNS.PLANT = getAllPlantNames();
    VALIDATION.DROPDOWNS.CATEGORY = CONFIG.CATEGORIES;
}
// =============================================================================
// BACKWARDS-COMPATIBLE GLOBAL ALIASES
// =============================================================================
// Some legacy modules expect these top-level constants to exist.
// Prefer using `SCHEMA.*` directly in new code.
const MAIN_TRACKER_COLUMNS = SCHEMA.MAIN_TRACKER_COLUMNS;
const MAIN_TRACKER_COLUMN_COUNT = 16;
const ZONE_TRACKER_COLUMNS = SCHEMA.ZONE_TRACKER_COLUMNS;
const ZONE_TRACKER_COLUMN_COUNT = 55; // Matches HEADERS.ZONE_TRACKER length
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testSchema() {
    console.log('=== SCHEMA TEST ===');
    // Initialize
    initializeValidation();
    // Test field validation
    console.log('\nField Validation Tests:');
    console.log('Valid Plant:', validateSchemaField_('Plant', 'Bozrah'));
    console.log('Invalid Plant:', validateSchemaField_('Plant', 'FakePlant'));
    console.log('Valid Action ID:', validateSchemaField_('Action ID', 'E-BOZR-25-0001'));
    console.log('Invalid Action ID:', validateSchemaField_('Action ID', 'INVALID'));
    // Test action validation
    const testAction = {
        plant: 'Bozrah',
        category: 'Equipment Failure',
        issueDescription: 'Test issue description for validation',
        responsible: 'John Doe',
        targetDate: '2025-12-31'
    };
    console.log('\nAction Validation:', validateQuickEntry(testAction));
    // Test transformations
    const row = actionToRow(testAction);
    console.log('\nAction to Row:', row.slice(0, 10));
    const action = rowToAction(row);
    console.log('Row to Action:', action.plant, action.category);
    console.log('\n=== TEST COMPLETE ===');
}
