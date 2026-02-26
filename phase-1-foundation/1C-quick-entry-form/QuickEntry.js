/**
* ASU Process Engineering Tracker - Quick Entry Module
* Version: 1.0
*
* Provides the Phase 1C 12-field entry experience with conditional logic
* for rapid capture during biweekly meetings while preserving data quality.
*
* Base Fields (always visible):
* 1. Plant
* 2. Source Type
* 3. System Tag
* 4. Category
* 5. Sub-Category
* 6. Production Impact
* 7. Issue Description
* 8. Immediate Action
* 9. Responsible Party
* 10. Target Date
* 11. Priority
* 12. Notes/Comments
*
* Conditional Fields (shown based on category):
* - MOC Required (Controls, Process, Maintenance)
* - Work Order # (Equipment, Controls, Valve, Instrumentation, Maintenance)
* - RCA Required (Quality, Process, Upset/Shutdown)
* - ROCC Support (Process, Communication, Quality, Valve)
*
* Dependencies:
* - Config.gs (for plant codes, categories)
* - Schema.gs (for field validation)
* - IDGenerators.gs (for action ID generation)
* - DataAccess.gs (for saving entries)
*
* @author ASU Process Engineering Team
* @lastModified November 2025
*/
// ============================================
// QUICK ENTRY CONFIGURATION
// ============================================
/**
 * Quick Entry field configuration
 * Updated for simplified MOC/WO schema (no separate RCA/ROCC toggles)
 */
const QUICK_ENTRY_CONFIG = {
    // Field order for form
    FIELD_ORDER: [
        'plant',
        'sourceType',
        'systemTag',
        'category',
        'subCategory',
        'productionImpact',
        'issueDescription',
        'immediateAction',
        'responsible',
        'targetDate',
        'priority',
        'notes',
        'woNumber', // Simplified: just WO number (optional)
        'mocSapNumber' // Simplified: just MOC SAP# (optional)
    ],
    // Default values
    DEFAULTS: {
        status: 'Open',
        productionImpact: 'Minor',
        priority: 'Medium',
        sourceType: 'BW', // DEFAULT_SOURCE - hardcoded to avoid load order issues
        sourceCode: 'BW', // DEFAULT_SOURCE - hardcoded to avoid load order issues
        woStatus: 'Not Started',
        mocStatus: 'Not Started'
    },
    // Form settings
    FORM: {
        width: 700,
        height: 600,
        title: '⚡ Quick Entry'
    }
};
const QUICK_ENTRY_MAX_LENGTHS = {
    issueDescription: 500,
    immediateAction: 500,
    notes: 500
};
// Category-based conditional field rules
// Maps categories to fields that should be shown/prompted
const QUICK_ENTRY_CATEGORY_TRIGGERS = {
    // WO fields show for equipment-related categories
    woNumber: [
        'Equipment',
        'Controls',
        'Valve',
        'Instrumentation',
        'Maintenance',
        // Equipment taxonomy categories
        'Auxiliary Systems',
        'Cryogenic Systems',
        'Rotating Equipment',
        'Safety Systems',
        'Stationary Equipment'
    ],
    // MOC fields show primarily for process/controls changes, but can apply broadly
    mocSapNumber: [
        'Controls',
        'Process',
        'Maintenance',
        'Equipment',
        'Valve',
        'Instrumentation',
        // Equipment taxonomy categories
        'Auxiliary Systems',
        'Cryogenic Systems',
        'Rotating Equipment',
        'Safety Systems',
        'Stationary Equipment'
    ],
    // ROCC support typically applies to operational / process coordination categories
    roccSupport: [
        'Process',
        'Communication',
        'Quality',
        'Valve',
        'Upset/Shutdown'
    ]
};
// Toggle options for Yes/No fields
const QUICK_ENTRY_TOGGLE_OPTIONS = ['Yes', 'No'];
function applyQuickEntryDefaults(formData = {}) {
    const defaults = {
        status: QUICK_ENTRY_CONFIG.DEFAULTS.status,
        productionImpact: QUICK_ENTRY_CONFIG.DEFAULTS.productionImpact,
        priority: QUICK_ENTRY_CONFIG.DEFAULTS.priority,
        sourceType: QUICK_ENTRY_CONFIG.DEFAULTS.sourceType,
        sourceCode: QUICK_ENTRY_CONFIG.DEFAULTS.sourceCode || DEFAULT_SOURCE,
        woStatus: QUICK_ENTRY_CONFIG.DEFAULTS.woStatus,
        mocStatus: QUICK_ENTRY_CONFIG.DEFAULTS.mocStatus
    };
    const normalized = Object.assign({}, defaults, formData || {});
    normalized.sourceCode = normalized.sourceType || normalized.sourceCode || DEFAULT_SOURCE;
    return normalized;
}
function buildQuickEntryFormContext(context = {}) {
    const normalized = {
        plant: (context && context.plant) || '',
        zone: (context && context.zone) || '',
        filterByZone: (context && context.filterByZone) || false
    };
    if (!normalized.zone && normalized.plant && typeof getZoneFromPlant === 'function') {
        normalized.zone = getZoneFromPlant(normalized.plant) || '';
    }
    return normalized;
}
// Note: detectZoneFromActiveSheet() is defined in Config.gs as a shared utility
// This comment is kept for reference - the function is called from Config.gs
// ============================================
// FORM OPENING FUNCTIONS
// ============================================
/**
 * Open Quick Entry form dialog
 * @param {Object} context - Optional preset context (plant/zone)
 */
function openQuickEntry(context = {}) {
    // Auto-detect zone from active sheet if not provided
    if (!context.zone) {
        const detected = detectZoneFromActiveSheet();
        if (detected.filterByZone) {
            context.zone = detected.zone;
            context.filterByZone = true;
        }
    }
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1C-quick-entry-form/QuickEntryForm');
    const formContext = buildQuickEntryFormContext(context);
    template.formContext = formContext;
    // Performance: precompute dropdown options server-side and inject into HTML to avoid a second RPC.
    try {
        template.bootstrapOptions = getQuickEntryOptions(formContext);
    }
    catch (e) {
        template.bootstrapOptions = null;
    }
    const html = template.evaluate()
        .setWidth(QUICK_ENTRY_CONFIG.FORM.width)
        .setHeight(QUICK_ENTRY_CONFIG.FORM.height);
    SpreadsheetApp.getUi().showModalDialog(html, QUICK_ENTRY_CONFIG.FORM.title);
}
/**
 * Open Quick Entry form with pre-populated plant
 * @param {string} plant - Plant name to pre-select
 */
function openQuickEntryForPlant(plant) {
    const template = HtmlService.createTemplateFromFile('phase-1-foundation/1C-quick-entry-form/QuickEntryForm');
    const zone = plant ? getZoneFromPlant(plant) : '';
    const formContext = buildQuickEntryFormContext({
        plant: plant || '',
        zone: zone,
        filterByZone: !!zone // Filter plants dropdown to zone when opened from zone dashboard
    });
    template.formContext = formContext;
    // Performance: inject dropdown options to avoid an extra google.script.run call.
    try {
        template.bootstrapOptions = getQuickEntryOptions(formContext);
    }
    catch (e) {
        template.bootstrapOptions = null;
    }
    const html = template.evaluate()
        .setWidth(QUICK_ENTRY_CONFIG.FORM.width)
        .setHeight(QUICK_ENTRY_CONFIG.FORM.height);
    const titleSuffix = plant ? ` - ${plant}` : '';
    SpreadsheetApp.getUi().showModalDialog(html, `${QUICK_ENTRY_CONFIG.FORM.title}${titleSuffix}`);
}
// ============================================
// FORM DATA FUNCTIONS
// ============================================
/**
 * Get form dropdown options for Quick Entry form
 * Called from HTML form via google.script.run
 * @return {Object} Dropdown options for all fields
 */
function getQuickEntryOptions(context = {}) {
    const normalizedContext = buildQuickEntryFormContext(context);
    const zone = normalizedContext.zone || '';
    const filterByZone = normalizedContext.filterByZone || false;
    const cacheKey = `quickEntryOptions:${zone || 'ALL'}:${filterByZone ? 'Z' : 'ALL'}`;
    const compute = () => {
        const defaultTargetDate = getDefaultTargetDate();
        const defaults = {
            sourceType: QUICK_ENTRY_CONFIG.DEFAULTS.sourceType || DEFAULT_SOURCE,
            productionImpact: QUICK_ENTRY_CONFIG.DEFAULTS.productionImpact || '',
            priority: QUICK_ENTRY_CONFIG.DEFAULTS.priority || '',
            targetDate: defaultTargetDate
        };
        // Only filter plants by zone if explicitly set (zone tracker sheets)
        // Action Tracker and Meeting Log show all plants
        return {
            plants: (zone && filterByZone) ? getPlantList(zone) : getPlantList(),
            categories: CATEGORIES,
            subCategories: SUB_CATEGORIES,
            productionImpact: PRODUCTION_IMPACTS || [],
            priorities: PRIORITIES || [],
            responsible: RESPONSIBLE_PARTIES || [],
            sourceTypes: getSourceTypeOptions(),
            woStatuses: ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'],
            mocStatuses: ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'],
            conditionalRules: QUICK_ENTRY_CATEGORY_TRIGGERS,
            defaults: defaults,
            defaultDate: defaultTargetDate,
            context: normalizedContext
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
/**
 * Get list of plants for dropdown
 * @param {string} [zoneName] - Optional zone name to filter plants
 * @return {Array} Array of plant names
 */
function getPlantList(zoneName = '') {
    if (zoneName) {
        const plantsInZone = getPlantsInZone(zoneName) || [];
        if (plantsInZone.length > 0) {
            return plantsInZone.slice().sort();
        }
    }
    // Return all plants
    return getActivePlantNames();
}
/**
 * Get default target date (7 days from now)
 * @return {string} ISO date string
 */
function getDefaultTargetDate() {
    const targetDate = new Date();
    targetDate.setDate(targetDate.getDate() + 14);
    let timezone = Session.getScriptTimeZone();
    try {
        if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SYSTEM && CONFIG.SYSTEM.TIMEZONE) {
            timezone = CONFIG.SYSTEM.TIMEZONE;
        }
    }
    catch (e) { }
    return Utilities.formatDate(targetDate, timezone, 'yyyy-MM-dd');
}
function getSourceTypeOptions() {
    if (!SOURCE_TYPES) {
        return [];
    }
    return Object.values(SOURCE_TYPES).map(type => ({
        code: type.code,
        name: type.name,
        description: type.description
    }));
}
// ============================================
// ENTRY PROCESSING FUNCTIONS
// ============================================
/**
 * Process Quick Entry form submission
 * Called from HTML form via google.script.run
 * @param {Object} formData - Form data object from client
 * @return {Object} {success: boolean, actionId: string, error: string}
 */
function processQuickEntry(formData) {
    try {
        Logger.log('Processing Quick Entry submission...');
        Logger.log('Form data: ' + JSON.stringify(formData));
        const normalizedData = applyQuickEntryDefaults(formData || {});
        // Validate against shared DataValidation rules
        const validation = validateQuickEntryData(normalizedData);
        if (!validation.valid) {
            return {
                success: false,
                actionId: null,
                error: validation.errors.join('; ')
            };
        }
        const quickEntryValidation = validateQuickEntryForm_(normalizedData, { skipDataValidation: true });
        if (!quickEntryValidation.valid) {
            return {
                success: false,
                actionId: null,
                error: quickEntryValidation.errors.map(e => e.message).join('; ')
            };
        }
        // Sanitize input prior to persistence
        const sanitizedData = sanitizeQuickEntry(normalizedData);
        // Append ROCC support info to notes if present
        if (sanitizedData.roccSupport === 'Yes') {
            const roccInfo = [];
            roccInfo.push(`ROCC Support: ${sanitizedData.roccSupport}`);
            if (sanitizedData.roccType) {
                roccInfo.push(`ROCC Type: ${sanitizedData.roccType}`);
            }
            if (sanitizedData.roccNotes) {
                roccInfo.push(`ROCC Details: ${sanitizedData.roccNotes}`);
            }
            sanitizedData.notes = sanitizedData.notes
                ? sanitizedData.notes + '\n\n' + roccInfo.join('\n')
                : roccInfo.join('\n');
        }
        // Determine zone from plant and write to zone sheet
        const zone = getZoneFromPlant(sanitizedData.plant);
        const result = createZoneEntry(sanitizedData, zone);
        if (!result.success) {
            return {
                success: false,
                actionId: null,
                error: result.error
            };
        }
        Logger.log(`Quick Entry created: ${result.actionId} in ${zone} Zone`);
        const alertPayload = Object.assign({}, sanitizedData, {
            actionId: result.actionId,
            zone: zone
        });
        checkAndSendCriticalAlert(alertPayload);

        // ROCC Escalation: If ROCC Support is Yes, escalate to ROCC Dashboard
        if (sanitizedData.roccSupport === 'Yes') {
            try {
                const roccResult = escalateToROCCFromFormSubmission(alertPayload, zone, result.row);
                if (roccResult.success) {
                    Logger.log(`Quick Entry ROCC escalation successful: ${result.actionId}`);
                } else {
                    Logger.log(`Quick Entry ROCC escalation skipped/failed: ${roccResult.error}`);
                }
            } catch (roccError) {
                Logger.log(`Quick Entry ROCC escalation error: ${roccError.toString()}`);
                // Don't fail the submission - ROCC escalation is non-blocking
            }
        }

        return {
            success: true,
            actionId: result.actionId,
            row: result.row || null,
            zone: result.zone || null,
            error: null
        };
    }
    catch (error) {
        Logger.log('Quick Entry error: ' + error.toString());
        return {
            success: false,
            actionId: null,
            error: 'Unexpected error: ' + error.toString()
        };
    }
}
/**
 * Process multiple Quick Entries (batch mode)
 * @param {Array} entriesData - Array of form data objects
 * @return {Object} {success: boolean, created: Array, errors: Array}
 */
function processQuickEntryBatch(entriesData) {
    const results = {
        success: true,
        created: [],
        errors: []
    };
    for (let i = 0; i < entriesData.length; i++) {
        const result = processQuickEntry(entriesData[i]);
        if (result.success) {
            results.created.push({
                index: i,
                actionId: result.actionId
            });
        }
        else {
            results.success = false;
            results.errors.push({
                index: i,
                error: result.error
            });
        }
    }
    Logger.log(`Batch Quick Entry: ${results.created.length} created, ${results.errors.length} errors`);
    return results;
}
// ============================================
// VALIDATION FUNCTIONS
// ============================================
/**
 * Validate Quick Entry form data
 * @param {Object} formData - Form data to validate
 * @return {Object} {valid: boolean, errors: Array}
 */
function validateQuickEntryForm_(formData, options = {}) {
    const normalizedData = applyQuickEntryDefaults(formData || {});
    const errors = [];
    if (!options.skipDataValidation && typeof validateQuickEntryData === 'function') {
        const validation = validateQuickEntryData(normalizedData);
        if (!validation.valid) {
            validation.errors.forEach(message => errors.push({ field: 'form', message }));
        }
    }
    formData = normalizedData;
    // Required field validation
    // Note: immediateAction is only required for ROCC responsible party
    const responsible = formData.responsible ? String(formData.responsible).trim().toLowerCase() : '';
    const isRocc = responsible.indexOf('rocc') >= 0;
    const requiredFields = [
        { field: 'plant', label: 'Plant' },
        { field: 'sourceType', label: 'Source Type' },
        { field: 'systemTag', label: 'System Tag' },
        { field: 'category', label: 'Category' },
        { field: 'productionImpact', label: 'Production Impact' },
        { field: 'issueDescription', label: 'Issue Description' },
        { field: 'responsible', label: 'Responsible Party' },
        { field: 'targetDate', label: 'Target Date' },
        { field: 'priority', label: 'Priority' }
    ];
    // Add immediateAction as required only for ROCC
    if (isRocc) {
        requiredFields.push({ field: 'immediateAction', label: 'Immediate Action' });
    }
    requiredFields.forEach(req => {
        if (!formData[req.field] || formData[req.field].toString().trim() === '') {
            errors.push({ field: req.field, message: `${req.label} is required` });
        }
    });
    // Plant validation
    if (formData.plant) {
        const validPlants = getPlantList();
        if (!validPlants.includes(formData.plant)) {
            errors.push({ field: 'plant', message: `Invalid plant: ${formData.plant}` });
        }
    }
    // Source type validation
    if (formData.sourceType && !isValidSourceType(formData.sourceType)) {
        errors.push({ field: 'sourceType', message: 'Invalid source type selection' });
    }
    // System tag validation
    if (formData.systemTag && !isValidSystemTag(formData.systemTag)) {
        errors.push({ field: 'systemTag', message: 'System tag must be 2-100 characters' });
    }
    // Category & sub-category validation
    const category = formData.category;
    if (category && !CATEGORIES.includes(category)) {
        errors.push({ field: 'category', message: `Invalid category: ${category}` });
    }
    if (formData.subCategory) {
        const validSubs = category ? getSubCategories(category) : [];
        if (!validSubs.includes(formData.subCategory)) {
            errors.push({ field: 'subCategory', message: 'Invalid sub-category for selected category' });
        }
    }
    // Production impact validation
    if (formData.productionImpact && PRODUCTION_IMPACTS && !PRODUCTION_IMPACTS.includes(formData.productionImpact)) {
        errors.push({ field: 'productionImpact', message: `Invalid production impact: ${formData.productionImpact}` });
    }
    // Description & action lengths
    if (formData.issueDescription) {
        if (formData.issueDescription.length < 10) {
            errors.push({ field: 'issueDescription', message: 'Issue description must be at least 10 characters' });
        }
        else if (formData.issueDescription.length > QUICK_ENTRY_MAX_LENGTHS.issueDescription) {
            errors.push({ field: 'issueDescription', message: `Issue description must not exceed ${QUICK_ENTRY_MAX_LENGTHS.issueDescription} characters` });
        }
    }
    if (formData.immediateAction) {
        if (formData.immediateAction.length < 10) {
            errors.push({ field: 'immediateAction', message: 'Immediate action must be at least 10 characters' });
        }
        else if (formData.immediateAction.length > QUICK_ENTRY_MAX_LENGTHS.immediateAction) {
            errors.push({ field: 'immediateAction', message: `Immediate action must not exceed ${QUICK_ENTRY_MAX_LENGTHS.immediateAction} characters` });
        }
    }
    if (formData.notes && formData.notes.length > QUICK_ENTRY_MAX_LENGTHS.notes) {
        errors.push({ field: 'notes', message: `Notes must not exceed ${QUICK_ENTRY_MAX_LENGTHS.notes} characters` });
    }
    // Responsible & priority validation
    if (formData.responsible && RESPONSIBLE_PARTIES && !RESPONSIBLE_PARTIES.includes(formData.responsible)) {
        errors.push({ field: 'responsible', message: 'Invalid responsible party' });
    }
    if (formData.priority && PRIORITIES && !PRIORITIES.includes(formData.priority)) {
        errors.push({ field: 'priority', message: 'Invalid priority selection' });
    }
    // Target date validation (must be today or future)
    if (formData.targetDate) {
        const targetDate = parseDate(formData.targetDate);
        if (isNaN(targetDate.getTime())) {
            errors.push({ field: 'targetDate', message: 'Invalid date format' });
        }
        else {
            const today = new Date();
            today.setHours(0, 0, 0, 0);
            if (targetDate < today) {
                errors.push({ field: 'targetDate', message: 'Target date must be today or in the future' });
            }
        }
    }
    // Work order validation (when provided) - flexible format
    if (formData.workOrder) {
        const wo = String(formData.workOrder).trim();
        if (wo.length < 1 || wo.length > 50) {
            errors.push({ field: 'workOrder', message: 'Work Order # must be 1-50 characters' });
        }
    }
    // WO/MOC status validation (simplified - optional fields)
    const validWoStatuses = ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'];
    const validMocStatuses = ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'];
    if (formData.woStatus && !validWoStatuses.includes(formData.woStatus)) {
        errors.push({ field: 'woStatus', message: 'Invalid Work Order status' });
    }
    if (formData.mocStatus && !validMocStatuses.includes(formData.mocStatus)) {
        errors.push({ field: 'mocStatus', message: 'Invalid MOC status' });
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Validate single field value
 * @param {string} fieldName - Field name
 * @param {*} value - Field value
 * @return {Object} {valid: boolean, error: string}
 */
function validateQuickEntryField(fieldName, value) {
    let error = null;
    if (typeof validateField === 'function') {
        const fieldResult = validateField(fieldName, value, { [fieldName]: value });
        if (fieldResult && !fieldResult.valid) {
            error = fieldResult.errors && fieldResult.errors.length > 0
                ? fieldResult.errors[0]
                : 'Invalid value';
        }
    }
    if (!error) {
        switch (fieldName) {
            case 'plant':
                if (value && !getPlantList().includes(value)) {
                    error = `Invalid plant: ${value}`;
                }
                break;
            case 'sourceType':
                if (value && !isValidSourceType(value)) {
                    error = 'Invalid source type selection';
                }
                break;
            case 'systemTag':
                if (value && !isValidSystemTag(value)) {
                    error = 'System tag must be 2-100 characters';
                }
                break;
            case 'category':
                if (value && !CATEGORIES.includes(value)) {
                    error = `Invalid category: ${value}`;
                }
                break;
            case 'productionImpact':
                if (value && PRODUCTION_IMPACTS && !PRODUCTION_IMPACTS.includes(value)) {
                    error = `Invalid production impact: ${value}`;
                }
                break;
            case 'issueDescription':
                if (value && value.length < 10) {
                    error = 'Issue description must be at least 10 characters';
                }
                else if (value && value.length > QUICK_ENTRY_MAX_LENGTHS.issueDescription) {
                    error = `Issue description must not exceed ${QUICK_ENTRY_MAX_LENGTHS.issueDescription} characters`;
                }
                break;
            case 'immediateAction':
                if (value && value.length < 10) {
                    error = 'Immediate action must be at least 10 characters';
                }
                else if (value && value.length > QUICK_ENTRY_MAX_LENGTHS.immediateAction) {
                    error = `Immediate action must not exceed ${QUICK_ENTRY_MAX_LENGTHS.immediateAction} characters`;
                }
                break;
            case 'notes':
                if (value && value.length > QUICK_ENTRY_MAX_LENGTHS.notes) {
                    error = `Notes must not exceed ${QUICK_ENTRY_MAX_LENGTHS.notes} characters`;
                }
                break;
            case 'priority':
                if (value && PRIORITIES && !PRIORITIES.includes(value)) {
                    error = 'Invalid priority selection';
                }
                break;
            case 'woNumber':
                if (value && (value.length < 1 || value.length > 50)) {
                    error = 'WO Number must be 1-50 characters';
                }
                break;
            case 'mocSapNumber':
                if (value && (value.length < 1 || value.length > 50)) {
                    error = 'MOC SAP# must be 1-50 characters';
                }
                break;
            case 'woStatus':
                const validWoStatuses = ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'];
                if (value && !validWoStatuses.includes(value)) {
                    error = 'Invalid Work Order status';
                }
                break;
            case 'mocStatus':
                const validMocStatuses = ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'];
                if (value && !validMocStatuses.includes(value)) {
                    error = 'Invalid MOC status';
                }
                break;
            case 'targetDate':
                if (value) {
                    const date = parseDate(value);
                    if (isNaN(date.getTime())) {
                        error = 'Invalid date format';
                    }
                }
                break;
        }
    }
    return {
        valid: !error,
        error: error
    };
}
// ============================================
// SANITIZATION FUNCTIONS
// ============================================
/**
 * Sanitize Quick Entry form data
 * @param {Object} formData - Raw form data
 * @return {Object} Sanitized form data
 */
function sanitizeQuickEntry(formData) {
    const data = applyQuickEntryDefaults(formData || {});
    const sourceType = sanitizeString(data.sourceType || data.sourceCode || DEFAULT_SOURCE);
    return {
        plant: sanitizeString(data.plant),
        sourceType: sourceType,
        sourceCode: sourceType || DEFAULT_SOURCE,
        systemTag: sanitizeSystemTag(data.systemTag),
        category: sanitizeString(data.category),
        subCategory: sanitizeString(data.subCategory),
        productionImpact: sanitizeString(data.productionImpact),
        issueDescription: sanitizeText(data.issueDescription, QUICK_ENTRY_MAX_LENGTHS.issueDescription),
        immediateAction: sanitizeText(data.immediateAction, QUICK_ENTRY_MAX_LENGTHS.immediateAction),
        responsible: sanitizeString(data.responsible),
        targetDate: sanitizeString(data.targetDate),
        priority: sanitizeString(data.priority || QUICK_ENTRY_CONFIG.DEFAULTS.priority),
        status: sanitizeString(data.status || QUICK_ENTRY_CONFIG.DEFAULTS.status),
        notes: sanitizeText(data.notes, QUICK_ENTRY_MAX_LENGTHS.notes),
        // Simplified WO/MOC fields
        woNumber: sanitizeString(data.woNumber || data.workOrder),
        woStatus: sanitizeString(data.woStatus || QUICK_ENTRY_CONFIG.DEFAULTS.woStatus),
        woFollowupDate: sanitizeString(data.woFollowupDate),
        mocSapNumber: sanitizeString(data.mocSapNumber || data.mocNumber),
        mocStatus: sanitizeString(data.mocStatus || QUICK_ENTRY_CONFIG.DEFAULTS.mocStatus),
        mocFollowupDate: sanitizeString(data.mocFollowupDate),
        // ROCC Support
        roccSupport: sanitizeString(data.roccSupport),
        roccType: sanitizeString(data.roccType),
        roccNotes: sanitizeText(data.roccNotes, 200)
    };
}
function isValidYesNo(value) {
    return QUICK_ENTRY_TOGGLE_OPTIONS.includes(value);
}
function isValidSourceType(sourceType) {
    if (!sourceType || !SOURCE_TYPES)
        return false;
    return Object.prototype.hasOwnProperty.call(SOURCE_TYPES, sourceType) ||
        Object.values(SOURCE_TYPES).some(type => type.code === sourceType);
}
function isValidSystemTag(tag) {
    if (!tag)
        return false;
    // Allow any text 2-100 characters (free-form: "FIC-7038", "Feed Compressor", etc.)
    const trimmed = String(tag).trim();
    return trimmed.length >= 2 && trimmed.length <= 100;
}
function isCategoryConditional(fieldKey, category) {
    if (!category)
        return false;
    const list = QUICK_ENTRY_CATEGORY_TRIGGERS[fieldKey] || [];
    return list.includes(category);
}
/**
 * Sanitize string input
 * @param {string} str - Input string
 * @return {string} Sanitized string
 */
function sanitizeString(str) {
    if (!str)
        return '';
    return String(str).trim();
}
/**
 * Sanitize system tag
 * @param {string} tag - System tag
 * @return {string} Sanitized tag (uppercase, normalized)
 */
function sanitizeSystemTag(tag) {
    if (!tag)
        return '';
    // Allow free-form text, just trim and remove dangerous characters
    return String(tag).trim().replace(/[<>]/g, '').substring(0, 100);
}
/**
 * Sanitize text area input
 * @param {string} text - Text input
 * @param {number} maxLength - Maximum length
 * @return {string} Sanitized text
 */
function sanitizeText(text, maxLength) {
    if (!text)
        return '';
    let sanitized = String(text).trim();
    // Use shared utility for HTML stripping
    if (typeof stripHtml === 'function') {
        sanitized = stripHtml(sanitized);
    }
    else {
        sanitized = sanitized.replace(/<[^>]*>/g, '');
    }
    // Truncate if necessary
    if (sanitized.length > maxLength) {
        sanitized = sanitized.substring(0, maxLength - 3) + '...';
    }
    return sanitized;
}
/**
 * Parse date string to Date object
 * @param {string} dateStr - Date string (YYYY-MM-DD or similar)
 * @return {Date} Date object
 */
function parseDate(dateStr) {
    if (!dateStr)
        return new Date();
    if (dateStr instanceof Date)
        return dateStr;
    // Handle ISO date string
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) {
        // Try alternate formats
        const parts = dateStr.split(/[-\/]/);
        if (parts.length === 3) {
            // Assume YYYY-MM-DD or MM-DD-YYYY
            if (parts[0].length === 4) {
                return new Date(parts[0], parts[1] - 1, parts[2]);
            }
            else {
                return new Date(parts[2], parts[0] - 1, parts[1]);
            }
        }
        return new Date(); // Default to today if parsing fails
    }
    return date;
}
// ============================================
// CRITICAL ALERT CHECK
// ============================================
/**
 * Check if entry requires critical alert and send if needed
 * @param {Object} entryData - Entry data object
 */
function checkAndSendCriticalAlert(entryData) {
    // Check for critical production impact
    if (entryData.productionImpact === 'Critical') {
        Logger.log(`Critical production impact detected: ${entryData.actionId}`);
        try {
            sendCriticalAlert(entryData, 'New item with critical production impact');
        }
        catch (error) {
            Logger.log(`Failed to send critical alert: ${error.toString()}`);
        }
    }
    // Check for high priority items
    else if (entryData.priority === 'High') {
        Logger.log(`High priority item detected: ${entryData.actionId}`);
        try {
            sendCriticalAlert(entryData, 'New high priority item entered');
        }
        catch (error) {
            Logger.log(`Failed to send critical alert: ${error.toString()}`);
        }
    }
}
// ============================================
// UTILITY FUNCTIONS FOR FORM
// ============================================
/**
 * Get next suggested system tag based on plant
 * @param {string} plant - Plant name
 * @return {string} Suggested system tag prefix
 */
function getSuggestedSystemTag(plant) {
    // Get recent system tags for this plant
    const entries = getEntriesByPlant(plant);
    // Extract unique tag prefixes
    const tagPrefixes = {};
    entries.forEach(entry => {
        if (entry.systemTag) {
            const prefix = entry.systemTag.match(/^[A-Z]{2,4}/)?.[0];
            if (prefix) {
                tagPrefixes[prefix] = (tagPrefixes[prefix] || 0) + 1;
            }
        }
    });
    // Return most common prefix or empty
    const sorted = Object.entries(tagPrefixes).sort((a, b) => Number(b[1]) - Number(a[1]));
    return sorted.length > 0 ? sorted[0][0] + '-' : '';
}
/**
 * Get recent issues for duplicate checking
 * @param {string} plant - Plant name
 * @param {number} days - Days to look back
 * @return {Array} Recent issues for the plant
 */
function getRecentIssues(plant, days = 30) {
    const entries = getEntriesByPlant(plant);
    const cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - days);
    return entries
        .filter(e => new Date(e.meetingDate) >= cutoff)
        .map(e => ({
            actionId: e.actionId,
            systemTag: e.systemTag,
            description: e.issueDescription?.substring(0, 100)
        }));
}
/**
 * Check for potential duplicate entry
 * @param {Object} formData - Form data to check
 * @return {Object} {isDuplicate: boolean, matches: Array}
 */
function checkForDuplicate(formData) {
    if (!formData.plant || !formData.systemTag) {
        return { isDuplicate: false, matches: [] };
    }
    const recentIssues = getRecentIssues(formData.plant, 14); // Last 2 weeks
    const matches = recentIssues.filter(issue => {
        // Check for exact system tag match
        if (issue.systemTag === formData.systemTag)
            return true;
        // Check for similar description
        if (formData.issueDescription && issue.description) {
            const similarity = calculateSimilarity(formData.issueDescription.toLowerCase(), issue.description.toLowerCase());
            if (similarity > 0.7)
                return true;
        }
        return false;
    });
    return {
        isDuplicate: matches.length > 0,
        matches: matches
    };
}
/**
 * Calculate simple text similarity (Jaccard similarity)
 * @param {string} str1 - First string
 * @param {string} str2 - Second string
 * @return {number} Similarity score (0-1)
 */
function calculateSimilarity(str1, str2) {
    const words1 = new Set(str1.split(/\s+/));
    const words2 = new Set(str2.split(/\s+/));
    let intersection = 0;
    words1.forEach(word => {
        if (words2.has(word))
            intersection++;
    });
    const union = words1.size + words2.size - intersection;
    return union > 0 ? intersection / union : 0;
}
// ============================================
// FORM HELPERS
// ============================================
/**
 * Include HTML file content (for templating)
 * @param {string} filename - File to include
 * @return {string} File contents
 */
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
/**
 * Get CSS styles for form (inline)
 * @return {string} CSS styles
 */
function getFormStyles() {
    return `
    <style>
      * { box-sizing: border-box; }
      body { 
        font-family: Arial, sans-serif; 
        margin: 0; 
        padding: 20px; 
        background: #f5f5f5; 
      }
      .form-container {
        background: white;
        border-radius: 8px;
        padding: 25px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }
      h2 { 
        color: #006272; 
        margin-top: 0;
        border-bottom: 2px solid #006272;
        padding-bottom: 10px;
      }
      .form-grid { 
        display: grid; 
        grid-template-columns: 1fr 1fr; 
        gap: 15px; 
      }
      .form-group { margin-bottom: 15px; }
      .form-group.full-width { grid-column: span 2; }
      label { 
        display: block; 
        font-weight: bold; 
        margin-bottom: 5px; 
        color: #333;
      }
      label .required { color: #cc0000; }
      input, select, textarea { 
        width: 100%; 
        padding: 10px; 
        border: 1px solid #ddd; 
        border-radius: 4px;
        font-size: 14px;
      }
      input:focus, select:focus, textarea:focus {
        outline: none;
        border-color: #006272;
        box-shadow: 0 0 0 2px rgba(0,98,114,0.2);
      }
      textarea { min-height: 80px; resize: vertical; }
      .error-text { color: #cc0000; font-size: 12px; margin-top: 4px; }
      .btn { 
        padding: 12px 24px; 
        background: #006272; 
        color: white; 
        border: none; 
        border-radius: 4px; 
        cursor: pointer;
        font-size: 16px;
        font-weight: bold;
      }
      .btn:hover { background: #004d5a; }
      .btn:disabled { background: #cccccc; cursor: not-allowed; }
      .btn-secondary {
        background: #f5f5f5;
        color: #333;
        border: 1px solid #ddd;
      }
      .btn-secondary:hover { background: #e0e0e0; }
      .button-group { 
        display: flex; 
        gap: 10px; 
        margin-top: 20px; 
        justify-content: flex-end;
      }
      #status { 
        margin-top: 15px; 
        padding: 12px; 
        border-radius: 4px;
        display: none;
      }
      .status-success { 
        background: #d4edda; 
        color: #155724; 
        border: 1px solid #c3e6cb;
      }
      .status-error { 
        background: #f8d7da; 
        color: #721c24;
        border: 1px solid #f5c6cb;
      }
      .status-loading {
        background: #fff3cd;
        color: #856404;
        border: 1px solid #ffeeba;
      }
      .char-count {
        font-size: 11px;
        color: #666;
        text-align: right;
      }
    </style>
  `;
}
// ============================================
// TEST FUNCTIONS
// ============================================
/**
 * Test Quick Entry module
 */
function testQuickEntry() {
    Logger.log('=== Quick Entry Module Test ===');
    // Test options retrieval
    Logger.log('Testing options retrieval...');
    const options = getQuickEntryOptions();
    Logger.log(`✓ Plants: ${options.plants.length}`);
    Logger.log(`✓ Categories: ${options.categories.length}`);
    // Test validation - valid data
    Logger.log('Testing validation with valid data...');
    const validData = {
        plant: 'Bozrah',
        systemTag: 'FIC-7038',
        category: 'Instrumentation - Field',
        productionImpact: 'Minor',
        issueDescription: 'Flow controller showing erratic readings during startup',
        immediateAction: 'Calibrate transmitter and inspect wiring',
        responsible: 'Zone Engineer',
        targetDate: getDefaultTargetDate(),
        priority: 'Medium'
    };
    const validResult = validateQuickEntryForm_(validData);
    Logger.log(`✓ Valid data validation: ${validResult.valid ? 'PASSED' : 'FAILED'}`);
    // Test validation - invalid data
    Logger.log('Testing validation with invalid data...');
    const invalidData = {
        plant: '',
        issueDescription: 'Too short'
    };
    const invalidResult = validateQuickEntryForm_(invalidData);
    Logger.log(`✓ Invalid data validation: ${!invalidResult.valid ? 'PASSED' : 'FAILED'}`);
    Logger.log(`  Errors: ${invalidResult.errors.map(e => e.field).join(', ')}`);
    // Test sanitization
    Logger.log('Testing sanitization...');
    const dirtyData = {
        plant: '  Bozrah  ',
        systemTag: 'fic-7038!@#',
        issueDescription: '<script>alert("test")</script>Normal text'
    };
    const sanitized = sanitizeQuickEntry(dirtyData);
    Logger.log(`✓ Plant sanitized: "${sanitized.plant}"`);
    Logger.log(`✓ System tag sanitized: "${sanitized.systemTag}"`);
    Logger.log(`✓ Description sanitized: "${sanitized.issueDescription}"`);
    // Test duplicate check
    Logger.log('Testing duplicate check...');
    const duplicateResult = checkForDuplicate(validData);
    Logger.log(`✓ Duplicate check: ${duplicateResult.isDuplicate ? 'Found matches' : 'No duplicates'}`);
    Logger.log('=== Quick Entry Test Complete ===');
}

