// @ts-nocheck
/**
 * ============================================================================
 * DATAVALIDATION.GS - ASU Process Engineering Tracker Data Validation
 * ============================================================================
 *
 * Purpose: Provides input validation, reference data management, and
 *          data integrity functions for the tracker system.
 *
 * Version: 1.0
 * Date: November 29, 2025
 *
 * Dependencies: Config.gs, Schema.gs
 *
 * ============================================================================
 */
// =============================================================================
// VALIDATION CONSTANTS & HELPERS
// =============================================================================
/**
 * Shared yes/no dropdown options
 * @constant {Array}
 */
const YES_NO_OPTIONS = ['Yes', 'No'];
/**
 * Get flattened, deduplicated list of all sub-categories
 * @returns {Array<string>} Sorted list of sub-category values
 */
function getAllSubCategoryOptions() {
    const values = new Set();
    Object.values(SUB_CATEGORIES).forEach(subList => {
        if (!Array.isArray(subList))
            return;
        subList.filter(Boolean).forEach(sub => values.add(sub));
    });
    return Array.from(values).sort();
}
/**
 * Get available work order statuses (falls back to default list)
 * @returns {Array<string>} Work order status options
 */
function getWorkOrderStatusOptions() {
    if (typeof FIELD_DEFINITIONS !== 'undefined') {
        const woField = FIELD_DEFINITIONS.woStatus;
        if (woField && Array.isArray(woField.options) && woField.options.length) {
            return woField.options;
        }
    }
    return ['Not Started', 'In Progress', 'On Hold', 'Complete'];
}
/**
 * Get escalation level options (defaulting to Alert config values)
 * @returns {Array<string>} Escalation level values
 */
function getEscalationLevelOptions() {
    if (typeof ALERT_CONFIG !== 'undefined' && ALERT_CONFIG.ESCALATION_LEVELS) {
        return Object.values(ALERT_CONFIG.ESCALATION_LEVELS);
    }
    return ['Local', 'Zone', 'Division', 'Corporate'];
}
// =============================================================================
// FORM DATA VALIDATION
// =============================================================================
/**
 * Validate Quick Entry form data
 * @param {Object} data - Form data object
 * @returns {Object} Validation result with valid flag and errors array
 */
function validateQuickEntryData(data) {
    const errors = [];
    // Required field checks
    if (!data.plant || !isValidPlant(data.plant)) {
        errors.push('Valid plant is required');
    }
    if (!data.category || !isValidCategory(data.category)) {
        errors.push('Valid category is required');
    }
    if (!data.priority || !isValidPriority(data.priority)) {
        errors.push('Valid priority is required');
    }
    if (!data.issueDescription || data.issueDescription.trim().length < 10) {
        errors.push('Issue description must be at least 10 characters');
    }
    if (!data.responsible || data.responsible.trim().length < 2) {
        errors.push('Responsible person is required');
    }
    // Optional field validation
    if (data.targetDate && !isValidDate(data.targetDate)) {
        errors.push('Invalid target date format');
    }
    if (data.issueDescription && data.issueDescription.length > 2000) {
        errors.push('Issue description must be less than 2000 characters');
    }
    if (data.notes && data.notes.length > 5000) {
        errors.push('Notes must be less than 5000 characters');
    }
    // Conditional validation - only require MOC number if MOC is explicitly "Yes"
    // Note: "No" and "TBD" don't require a number
    // This validation is now optional - MOC number can be added later
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Validate Full Entry form data
 * @param {Object} data - Form data object
 * @returns {Object} Validation result with valid flag and errors array
 */
function validateFullEntryData(data) {
    // Start with quick entry validation
    const result = validateQuickEntryData(data);
    const errors = result.errors;
    // Additional Full Entry validations
    if (data.subCategory && !isValidSubCategory(data.category, data.subCategory)) {
        errors.push('Invalid sub-category for selected category');
    }
    if (data.productionImpact && !PRODUCTION_IMPACTS.includes(data.productionImpact)) {
        errors.push('Invalid production impact level');
    }
    if (data.environmentalImpact && !ENVIRONMENTAL_IMPACTS.includes(data.environmentalImpact)) {
        errors.push('Invalid environmental impact level');
    }
    if (data.qualityImpact && !QUALITY_IMPACTS.includes(data.qualityImpact)) {
        errors.push('Invalid quality impact level');
    }
    if (data.status && !isValidStatus(data.status)) {
        errors.push('Invalid status');
    }
    if (data.percentComplete !== undefined) {
        const pct = parseFloat(data.percentComplete);
        if (isNaN(pct) || pct < 0 || pct > 100) {
            errors.push('Percent complete must be between 0 and 100');
        }
    }
    // MOC status validation (simplified - just status dropdown)
    const validMocStatuses = ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'];
    if (data.mocStatus && !validMocStatuses.includes(data.mocStatus)) {
        errors.push('Invalid MOC status');
    }
    // WO status validation (simplified)
    const validWoStatuses = ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'];
    if (data.woStatus && !validWoStatuses.includes(data.woStatus)) {
        errors.push('Invalid Work Order status');
    }
    // Actual cost validation (RCA field - captured on completion)
    if (data.actualCost !== undefined && data.actualCost !== '') {
        const cost = parseFloat(data.actualCost);
        if (isNaN(cost) || cost < 0) {
            errors.push('Actual cost must be a positive number');
        }
    }
    // Completion validation
    if (data.status === 'Complete') {
        if (!data.correctiveAction || data.correctiveAction.trim().length < 10) {
            errors.push('Corrective action is required when completing an issue');
        }
        if (!data.completionDate) {
            errors.push('Completion date is required when completing an issue');
        }
    }
    // Production loss validation
    if (data.prodLossHours !== undefined && data.prodLossHours !== '') {
        const hours = parseFloat(data.prodLossHours);
        if (isNaN(hours) || hours < 0) {
            errors.push('Production loss hours must be a positive number');
        }
    }
    if (data.prodLossValue !== undefined && data.prodLossValue !== '') {
        const value = parseFloat(data.prodLossValue);
        if (isNaN(value) || value < 0) {
            errors.push('Production loss value must be a positive number');
        }
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
/**
 * Validate a single field value
 * @param {string} fieldName - Field name (from FIELD_DEFINITIONS)
 * @param {*} value - Value to validate
 * @param {Object} formData - Complete form data (for conditional validation)
 * @returns {Object} Validation result
 */
function validateField(fieldName, value, formData = {}) {
    // Optional: Check if FIELD_DEFINITIONS exists (from Schema.gs or other modules)
    if (typeof getFieldDefinition === 'undefined') {
        // Fallback: Basic validation without field definitions
        return { valid: true };
    }
    const fieldDef = getFieldDefinition(fieldName);
    if (!fieldDef) {
        return { valid: true }; // Unknown field, skip validation
    }
    const errors = [];
    // Required check (optional function)
    if (typeof isFieldRequired !== 'undefined' && isFieldRequired(fieldName, formData)) {
        if (value === undefined || value === null || value === '') {
            errors.push(`${fieldDef.name} is required`);
            return { valid: false, errors };
        }
    }
    // Skip further validation if empty and not required
    if (value === undefined || value === null || value === '') {
        return { valid: true };
    }
    // Type-specific validation (optional FIELD_TYPES)
    if (typeof FIELD_TYPES === 'undefined') {
        // Fallback: Basic type checking
        return { valid: true };
    }
    switch (fieldDef.type) {
        case FIELD_TYPES.TEXT:
            if (fieldDef.maxLength && value.length > fieldDef.maxLength) {
                errors.push(`${fieldDef.name} must be less than ${fieldDef.maxLength} characters`);
            }
            if (fieldDef.minLength && value.length < fieldDef.minLength) {
                errors.push(`${fieldDef.name} must be at least ${fieldDef.minLength} characters`);
            }
            break;
        case FIELD_TYPES.TEXTAREA:
            if (fieldDef.maxLength && value.length > fieldDef.maxLength) {
                errors.push(`${fieldDef.name} must be less than ${fieldDef.maxLength} characters`);
            }
            if (fieldDef.minLength && value.length < fieldDef.minLength) {
                errors.push(`${fieldDef.name} must be at least ${fieldDef.minLength} characters`);
            }
            break;
        case FIELD_TYPES.DROPDOWN:
            if (fieldDef.options && Array.isArray(fieldDef.options)) {
                if (!fieldDef.options.includes(value)) {
                    errors.push(`Invalid value for ${fieldDef.name}`);
                }
            }
            break;
        case FIELD_TYPES.DATE:
            if (!isValidDate(value)) {
                errors.push(`Invalid date format for ${fieldDef.name}`);
            }
            break;
        case FIELD_TYPES.NUMBER:
            const num = parseFloat(value);
            if (isNaN(num)) {
                errors.push(`${fieldDef.name} must be a number`);
            }
            else {
                if (fieldDef.min !== undefined && num < fieldDef.min) {
                    errors.push(`${fieldDef.name} must be at least ${fieldDef.min}`);
                }
                if (fieldDef.max !== undefined && num > fieldDef.max) {
                    errors.push(`${fieldDef.name} must be at most ${fieldDef.max}`);
                }
            }
            break;
        case FIELD_TYPES.PERCENT:
            const pct = parseFloat(value);
            if (isNaN(pct) || pct < 0 || pct > 100) {
                errors.push(`${fieldDef.name} must be between 0 and 100`);
            }
            break;
        case FIELD_TYPES.CURRENCY:
            const currency = parseFloat(value);
            if (isNaN(currency)) {
                errors.push(`${fieldDef.name} must be a valid number`);
            }
            break;
        case FIELD_TYPES.EMAIL:
            if (!isValidEmail(value)) {
                errors.push(`Invalid email format for ${fieldDef.name}`);
            }
            break;
        case FIELD_TYPES.URL:
            if (!isValidUrl(value)) {
                errors.push(`Invalid URL format for ${fieldDef.name}`);
            }
            break;
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
// =============================================================================
// TYPE VALIDATION HELPERS
// =============================================================================
/**
 * Check if a value is a valid date
 * @param {*} value - Value to check
 * @returns {boolean} True if valid date
 */
function isValidDate(value) {
    if (!value)
        return false;
    // If already a Date object
    if (value instanceof Date) {
        return !isNaN(value.getTime());
    }
    // Try to parse string
    const date = new Date(value);
    return !isNaN(date.getTime());
}
/**
 * Check if a value is a valid email format
 * @param {string} value - Value to check
 * @returns {boolean} True if valid email format
 */
function isValidEmailFormat(value) {
    if (!value || typeof value !== 'string')
        return false;
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    return emailRegex.test(value.trim());
}
/**
 * Check if a value is a valid URL
 * @param {string} value - Value to check
 * @returns {boolean} True if valid URL format
 */
function isValidUrl(value) {
    if (!value || typeof value !== 'string')
        return false;
    try {
        new URL(value);
        return true;
    }
    catch {
        return false;
    }
}
/**
 * Check if a sub-category is valid for a category
 * @param {string} category - Category name
 * @param {string} subCategory - Sub-category name
 * @returns {boolean} True if valid combination
 */
function isValidSubCategory(category, subCategory) {
    const validSubs = SUB_CATEGORIES[category];
    if (!validSubs)
        return false;
    return validSubs.includes(subCategory);
}
/**
 * Check if a required field has a value
 * @param {*} value - Value to check
 * @returns {boolean} True if has value
 */
function hasRequiredValue(value) {
    if (value === undefined || value === null)
        return false;
    if (typeof value === 'string' && value.trim() === '')
        return false;
    return true;
}
// =============================================================================
// INPUT SANITIZATION
// =============================================================================
/**
 * Sanitize text input to prevent XSS
 * @param {string} input - Input to sanitize
 * @returns {string} Sanitized input
 */
function sanitizeInput(input) {
    if (!input || typeof input !== 'string')
        return '';
    return input
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;')
        .replace(/\//g, '&#x2F;');
}
/**
 * Sanitize form data object
 * @param {Object} data - Form data to sanitize
 * @returns {Object} Sanitized form data
 */
function sanitizeFormData(data) {
    const sanitized = {};
    Object.entries(data).forEach(([key, value]) => {
        if (typeof value === 'string') {
            sanitized[key] = sanitizeInput(value);
        }
        else if (Array.isArray(value)) {
            sanitized[key] = value.map(v => typeof v === 'string' ? sanitizeInput(v) : v);
        }
        else {
            sanitized[key] = value;
        }
    });
    return sanitized;
}
/**
 * Strip HTML tags from string
 * @param {string} input - Input string
 * @returns {string} String without HTML tags
 */
function stripHTML_(input) {
    if (typeof stripHtml === 'function') {
        return stripHtml(input);
    }
    return (input || '').replace(/\u003c[^\u003e]*\u003e/g, '');
}
/**
 * Normalize whitespace in string
 * @param {string} input - Input string
 * @returns {string} Normalized string
 */
function normalizeWhitespace(input) {
    if (!input || typeof input !== 'string')
        return '';
    return input.replace(/\s+/g, ' ').trim();
}
// =============================================================================
// REFERENCE DATA MANAGEMENT
// =============================================================================
/**
 * Get all reference data from Reference Data sheet
 * @returns {Object} Object with all reference data
 */
function getAllReferenceData() {
    const sheet = getReferenceDataSheet();
    if (!sheet)
        return null;
    return {
        plants: ALL_PLANTS,
        zones: ALL_ZONES,
        categories: CATEGORIES,
        subCategories: SUB_CATEGORIES,
        priorities: PRIORITIES,
        statuses: STATUSES,
        productionImpacts: PRODUCTION_IMPACTS,
        environmentalImpacts: ENVIRONMENTAL_IMPACTS,
        qualityImpacts: QUALITY_IMPACTS,
        responsibleParties: RESPONSIBLE_PARTIES,
        // Simplified WO/MOC status options (no longer separate trackers)
        woStatuses: ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'],
        mocStatuses: ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'],
        escalationLevels: getEscalationLevelOptions(),
        yesNoOptions: YES_NO_OPTIONS,
        sourceTypes: Object.values(SOURCE_TYPES).map(s => ({ code: s.code, name: s.name }))
    };
}
/**
 * Get dropdown options for a specific field
 * @param {string} fieldName - Field name
 * @param {Object} context - Context for dependent dropdowns
 * @returns {Array} Array of options
 */
function getDropdownOptions(fieldName, context = {}) {
    switch (fieldName) {
        case 'plant':
            return ALL_PLANTS;
        case 'zone':
            return ALL_ZONES;
        case 'category':
            return CATEGORIES;
        case 'subCategory':
            if (context.category) {
                return getSubCategories(context.category);
            }
            return [];
        case 'priority':
            return PRIORITIES;
        case 'status':
            return STATUSES;
        case 'responsible':
        case 'secondaryOwner':
            return RESPONSIBLE_PARTIES;
        case 'productionImpact':
            return PRODUCTION_IMPACTS;
        case 'environmentalImpact':
            return ENVIRONMENTAL_IMPACTS;
        case 'qualityImpact':
            return QUALITY_IMPACTS;
        case 'woStatus':
            return ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'];
        case 'mocStatus':
            return ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'];
        case 'escalationLevel':
            return getEscalationLevelOptions();
        default:
            return [];
    }
}
/**
 * Get plants filtered by zone
 * @param {string} zoneName - Zone name
 * @returns {Array} Plants in zone
 */
function getPlantsByZoneForDropdown(zoneName) {
    return getPlantsInZone(zoneName);
}
// =============================================================================
// NAMED RANGE MANAGEMENT
// =============================================================================
/**
 * Setup all named ranges for data validation
 */
function setupNamedRanges() {
    const ss = getSpreadsheet();
    const refSheet = getReferenceDataSheet();
    if (!refSheet) {
        throw new Error('Reference Data sheet not found');
    }
    const namedRangeConfigs = [
        { names: ['PlantsList'], values: ALL_PLANTS },
        { names: ['ZonesList'], values: ALL_ZONES },
        { names: ['CategoriesList'], values: CATEGORIES },
        { names: ['SubCategoriesList'], values: getAllSubCategoryOptions() },
        { names: ['PrioritiesList', 'PriorityList'], values: PRIORITIES },
        { names: ['StatusesList', 'StatusList'], values: STATUSES },
        { names: ['ProductionImpactsList', 'ProductionImpactList'], values: PRODUCTION_IMPACTS },
        { names: ['EnvironmentalImpactsList', 'EnvironmentalImpactList'], values: ENVIRONMENTAL_IMPACTS },
        { names: ['QualityImpactsList', 'QualityImpactList'], values: QUALITY_IMPACTS },
        { names: ['ResponsibleList'], values: RESPONSIBLE_PARTIES },
        // Simplified WO/MOC status options (no longer separate trackers)
        { names: ['WOStatusList'], values: ['Not Started', 'In Progress', 'Complete', 'Cancelled', 'On Hold'] },
        { names: ['MOCStatusList'], values: ['Not Started', 'In Review', 'Approved', 'Implemented', 'Closed', 'Rejected'] },
        { names: ['YesNoList'], values: YES_NO_OPTIONS }
    ];
    let col = 1;
    let created = 0;
    namedRangeConfigs.forEach(config => {
        const values = typeof config.values === 'function' ? config.values() : config.values;
        if (!Array.isArray(values) || values.length === 0) {
            return;
        }
        const names = config.names || [config.name];
        const headerLabel = names[0];
        const matrix = values.map(value => [value]);
        refSheet.getRange(1, col).setValue(headerLabel);
        refSheet.getRange(2, col, matrix.length, 1).setValues(matrix);
        const range = refSheet.getRange(2, col, matrix.length, 1);
        names.forEach(name => setNamedRangeSafe(ss, name, range));
        created += names.length;
        col++;
    });
    Object.entries(SUB_CATEGORIES).forEach(([category, subs]) => {
        const header = `SubCat_${category.replace(/[^a-zA-Z0-9]/g, '')}`;
        if (!Array.isArray(subs) || subs.length === 0) {
            return;
        }
        const values = subs.filter(Boolean).map(value => [value]);
        if (values.length === 0) {
            return;
        }
        refSheet.getRange(1, col).setValue(header);
        refSheet.getRange(2, col, values.length, 1).setValues(values);
        const range = refSheet.getRange(2, col, values.length, 1);
        setNamedRangeSafe(ss, header, range);
        created++;
        col++;
    });
    console.log(`Created or refreshed ${created} named ranges`);
}
/**
 * Safely replace or create a named range
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss - Spreadsheet instance
 * @param {string} name - Named range identifier
 * @param {GoogleAppsScript.Spreadsheet.Range} range - Range to assign
 */
function setNamedRangeSafe(ss, name, range) {
    if (!name || !range)
        return;
    try {
        const existing = ss.getRangeByName(name);
        if (existing) {
            ss.removeNamedRange(name);
        }
    }
    catch (error) {
        // Ignore lookup errors
    }
    ss.setNamedRange(name, range);
}
/**
 * Get a named range as an array
 * @param {string} rangeName - Named range name
 * @returns {Array} Array of values
 */
function getNamedRangeValues(rangeName) {
    const ss = getSpreadsheet();
    const range = ss.getRangeByName(rangeName);
    if (!range)
        return [];
    return range.getValues().map(row => row[0]).filter(v => v !== '');
}
// =============================================================================
// SHEET DATA VALIDATION HELPERS
// =============================================================================
/**
 * Build a strict list validation rule
 * @param {Array<string>} options - Allowed values
 * @param {string} helpText - Help text shown to users
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation|null}
 */
function buildListValidationRule(options, helpText) {
    // Dropdowns removed by request: do not build list validations.
    // (We keep non-dropdown validations like dates/numbers elsewhere.)
    return null;
}
/**
 * Build a simple date validation rule
 * @param {string} helpText - Help text shown to users
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation}
 */
function buildDateValidationRule(helpText) {
    const builder = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false);
    if (helpText) {
        builder.setHelpText(helpText);
    }
    return builder.build();
}
/**
 * Build a numeric validation rule for non-negative numbers
 * @param {string} helpText - Help text shown to users
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation}
 */
function buildNonNegativeNumberRule(helpText) {
    const builder = SpreadsheetApp.newDataValidation()
        .requireNumberGreaterThanOrEqualTo(0)
        .setAllowInvalid(false);
    if (helpText) {
        builder.setHelpText(helpText);
    }
    return builder.build();
}
/**
 * Build a numeric validation rule for a bounded range
 * @param {number} min - Minimum value
 * @param {number} max - Maximum value
 * @param {string} helpText - Help text shown to users
 * @returns {GoogleAppsScript.Spreadsheet.DataValidation}
 */
function buildNumberRangeRule(min, max, helpText) {
    const builder = SpreadsheetApp.newDataValidation()
        .requireNumberBetween(min, max)
        .setAllowInvalid(false);
    if (helpText) {
        builder.setHelpText(helpText);
    }
    return builder.build();
}
/**
 * Apply a validation rule to an entire column (rows 2 through data rows)
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Target sheet
 * @param {number} columnIndex - 1-based column index
 * @param {number} lastRow - Last row to cover
 * @param {GoogleAppsScript.Spreadsheet.DataValidation|null} rule - Rule to apply
 */
function applyValidationToColumn(sheet, columnIndex, lastRow, rule) {
    if (!sheet || !columnIndex || !rule) {
        return;
    }
    const rowCount = Math.max(lastRow - 1, 1);
    const range = sheet.getRange(2, columnIndex, rowCount, 1);
    range.setDataValidation(rule);
}
// =============================================================================
// SHEET DATA VALIDATION RULES
// =============================================================================
/**
 * Apply data validation rules to a zone sheet
 * @param {string} zoneName - Zone name
 */
function applyZoneSheetValidation(zoneName) {
    const sheet = getZoneSheet(zoneName);
    if (!sheet)
        return;
    const lastRow = Math.max(sheet.getLastRow(), 100); // Apply rules across at least 100 rows
    const zonePlants = getPlantsInZone(zoneName) || [];
    const subCategories = getAllSubCategoryOptions();
    const workOrderStatuses = getWorkOrderStatusOptions();
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.PLANT.index, lastRow, buildListValidationRule(zonePlants.length ? zonePlants : ALL_PLANTS, 'Select a valid plant for this zone'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.CATEGORY.index, lastRow, buildListValidationRule(CATEGORIES, 'Select a valid category'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.SUB_CATEGORY.index, lastRow, buildListValidationRule(subCategories, 'Select a valid sub-category'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.PRODUCTION_IMPACT.index, lastRow, buildListValidationRule(PRODUCTION_IMPACTS, 'Select the production impact'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.PRIORITY.index, lastRow, buildListValidationRule(PRIORITIES, 'Select a priority level'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.STATUS.index, lastRow, buildListValidationRule(STATUSES, 'Select a status'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.RESPONSIBLE.index, lastRow, buildListValidationRule(RESPONSIBLE_PARTIES, 'Select a responsible owner'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.WO_STATUS.index, lastRow, buildListValidationRule(workOrderStatuses, 'Select the WO status'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.MOC_REQUIRED.index, lastRow, buildListValidationRule(YES_NO_OPTIONS, 'Specify whether MOC is required'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.TARGET_DATE.index, lastRow, buildDateValidationRule('Enter a valid target date'));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.PERCENT_COMPLETE.index, lastRow, buildNumberRangeRule(0, 100, '% Complete must be between 0 and 100'));
    const currencyHelp = 'Value must be zero or greater';
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.ACTUAL_COST.index, lastRow, buildNonNegativeNumberRule(currencyHelp));
    applyValidationToColumn(sheet, SCHEMA.ZONE_TRACKER_COLUMNS.POTENTIAL_DOLLARS.index, lastRow, buildNonNegativeNumberRule(currencyHelp));
    console.log(`Applied data validation to ${zoneName} Zone Tracker`);
}
/**
 * Apply data validation rules to all zone sheets
 */
function applyAllZoneValidation() {
    ALL_ZONES.forEach(zoneName => {
        applyZoneSheetValidation(zoneName);
    });
}
/**
 * Apply data validation rules to Action Tracker (slim 12-column format)
 * Action Tracker is a reference view; validation is minimal
 * Full validation is applied to Zone sheets (source of truth)
 */
function applyMainTrackerValidation() {
    const sheet = getMainTrackerSheet();
    if (!sheet)
        return;
    const lastRow = Math.max(sheet.getLastRow(), 100);
    // Slim 12-column format:
    // A=Action ID, B=Plant, C=Zone, D=System Tag, E=Category, F=Issue Description,
    // G=Status, H=Priority, I=Responsible, J=Target Date, K=Days Open, L=ROCC Support
    // Only apply validation to key columns
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.PLANT.index, lastRow, buildListValidationRule(ALL_PLANTS, 'Select a valid plant'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.ZONE.index, lastRow, buildListValidationRule(ALL_ZONES, 'Select a valid zone'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.CATEGORY.index, lastRow, buildListValidationRule(CATEGORIES, 'Select a valid category'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.STATUS.index, lastRow, buildListValidationRule(STATUSES, 'Select a status'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.PRIORITY.index, lastRow, buildListValidationRule(PRIORITIES, 'Select a priority level'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.RESPONSIBLE.index, lastRow, buildListValidationRule(RESPONSIBLE_PARTIES, 'Select a responsible owner'));
    applyValidationToColumn(sheet, SCHEMA.MAIN_TRACKER_COLUMNS.TARGET_DATE.index, lastRow, buildDateValidationRule('Enter a valid target date'));
    // Note: Additional columns (PERCENT_COMPLETE, ESTIMATED_COST, etc.) 
    // are in Zone sheets, not the slim Action Tracker
    console.log('Applied data validation to Action Tracker (slim 12-column format)');
}
/**
 * Apply all data validation rules
 */
function applyAllDataValidations() {
    setupNamedRanges();
    applyAllZoneValidation();
    applyMainTrackerValidation();
    SpreadsheetApp.getActiveSpreadsheet().toast('Data validation rules applied', 'Success', 3);
}
// =============================================================================
// RECIPIENT VALIDATION (For Emails)
// =============================================================================
/**
 * Validate and filter email recipients
 * @param {Array} recipients - Array of email addresses
 * @returns {Array} Array of valid email addresses
 */
function validateRecipients(recipients) {
    if (!Array.isArray(recipients)) {
        recipients = [recipients];
    }
    return recipients.filter(email => {
        if (!email || typeof email !== 'string')
            return false;
        return isValidEmail(email.trim());
    }).map(email => email.trim().toLowerCase());
}
/**
 * Get zone lead emails
 * @param {string} zoneName - Zone name
 * @returns {Array} Array of zone lead emails
 */
function getZoneLeadEmails(zoneName) {
    const setting = getSystemSetting(`${zoneName.toLowerCase()}ZoneLeadEmails`);
    if (!setting)
        return [];
    return validateRecipients(setting.split(','));
}
/**
 * Get all admin emails
 * @returns {Array} Array of admin emails
 */
function getAdminEmails() {
    const setting = getSystemSetting('adminEmails');
    if (!setting)
        return [];
    return validateRecipients(setting.split(','));
}
// =============================================================================
// DATA INTEGRITY CHECKS
// =============================================================================
/**
 * Check for orphaned records in Main Tracker
 * Records that exist in Main but not in any zone sheet
 * @returns {Array} Array of orphaned Action IDs
 */
function findOrphanedRecords() {
    const mainSheet = getMainTrackerSheet();
    if (!mainSheet)
        return [];
    const lastRow = mainSheet.getLastRow();
    if (lastRow < 2)
        return [];
    const mainData = mainSheet.getRange(2, 1, lastRow - 1, 2).getValues(); // Action ID and Zone
    const orphaned = [];
    mainData.forEach(row => {
        const actionId = row[0];
        const zone = row[1] || getZoneFromActionId(actionId);
        if (!actionId)
            return;
        // Skip closed issues (they're archived)
        const statusCol = MAIN_TRACKER_COLUMNS.STATUS.index;
        // Would need to get status too - simplified check
        if (zone) {
            const zoneRow = findRowByActionId(actionId, zone);
            if (zoneRow < 2) {
                // Check if in archive
                const archiveRow = findRowInArchive(actionId);
                if (archiveRow < 2) {
                    orphaned.push(actionId);
                }
            }
        }
        else {
            orphaned.push(actionId);
        }
    });
    return orphaned;
}
/**
 * Check for duplicate Action IDs across all sheets
 * @returns {Array} Array of duplicate Action IDs
 */
function findDuplicateActionIds() {
    const allIds = new Map();
    const duplicates = [];
    // Check all zone sheets
    ALL_ZONES.forEach(zoneName => {
        const sheet = getZoneSheet(zoneName);
        if (!sheet)
            return;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return;
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        ids.forEach((row, index) => {
            const id = row[0];
            if (!id)
                return;
            if (allIds.has(id)) {
                duplicates.push({
                    actionId: id,
                    locations: [allIds.get(id), `${zoneName}:${index + 2}`]
                });
            }
            else {
                allIds.set(id, `${zoneName}:${index + 2}`);
            }
        });
    });
    return duplicates;
}
/**
 * Run all data integrity checks
 * @returns {Object} Results of all checks
 */
function runDataIntegrityChecks() {
    const results = {
        orphanedRecords: findOrphanedRecords(),
        duplicateIds: findDuplicateActionIds(),
        timestamp: new Date(),
        hasIssues: false
    };
    results.hasIssues = results.orphanedRecords.length > 0 || results.duplicateIds.length > 0;
    if (results.hasIssues) {
        logChange('SYSTEM', 'INTEGRITY_CHECK', `Found ${results.orphanedRecords.length} orphaned records, ${results.duplicateIds.length} duplicates`);
    }
    return results;
}
// =============================================================================
// STATUS DROPDOWN SETUP FOR ZONE TRACKERS
// =============================================================================
/**
 * Set up Status dropdown with data validation in all Zone Tracker sheets
 * This enables the RCA popup to trigger when "Complete" is selected
 */
function setupStatusDropdowns() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const zoneSheets = Object.values(CONFIG.ZONE_SHEETS);
    const statusCol = SCHEMA.ZONE_TRACKER_COLUMNS.STATUS.index || 16; // Column P
    // Dropdowns removed by request: clear any existing dropdown validations on Status instead.
    Logger.log(`Clearing Status dropdown validations in ${zoneSheets.length} zone sheets`);
    zoneSheets.forEach(sheetName => {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            Logger.log(`Sheet not found: ${sheetName}`);
            return;
        }
        const lastRow = sheet.getLastRow();
        if (lastRow < 2) {
            Logger.log(`No data rows in ${sheetName}`);
            return;
        }
        const statusRange = sheet.getRange(2, statusCol, lastRow - 1, 1);
        statusRange.clearDataValidations();
        Logger.log(`Cleared Status dropdowns in ${sheetName}: rows 2-${lastRow}`);
    });
    SpreadsheetApp.getActiveSpreadsheet().toast(`Status dropdowns removed in ${zoneSheets.length} Zone Tracker sheets`, 'Setup Complete', 5);
}
/**
 * Apply Status dropdown to a specific range (called after new rows are added)
 * @param {Sheet} sheet - The sheet to apply validation to
 * @param {number} startRow - Starting row
 * @param {number} numRows - Number of rows to apply
 */
function applyStatusDropdownToRows(sheet, startRow, numRows) {
    // Dropdowns removed by request; leave status cells as free text.
    try {
        const statusCol = SCHEMA.ZONE_TRACKER_COLUMNS.STATUS?.index || 16;
        const statusRange = sheet.getRange(startRow, statusCol, numRows, 1);
        statusRange.clearDataValidations();
    }
    catch (e) { }
}
// =============================================================================
// ARCHIVE SHEET SETUP
// =============================================================================
/**
 * Master setup function - runs all sheet formatting and configuration
 * Call this once to set up all Zone Trackers, Archive, and formatting
 */
function setupAllSheets() {
    const ui = SpreadsheetApp.getUi();
    const result = ui.alert('🔧 Setup All Sheets', 'This will:\n\n' +
        '• Set up Status dropdowns in all Zone Trackers\n' +
        '• Create/update Archive sheet (55 columns)\n' +
        '• Freeze header row and Action ID column\n' +
        '• Protect sheets (Reference Data & Status column remain editable)\n\n' +
        'Continue?', ui.ButtonSet.YES_NO);
    if (result !== ui.Button.YES) {
        return;
    }
    const startTime = new Date();
    let steps = [];
    try {
        // Step 1: Setup Status Dropdowns
        SpreadsheetApp.getActiveSpreadsheet().toast('Setting up Status dropdowns...', 'Step 1/4', 10);
        setupStatusDropdowns();
        steps.push('✓ Status dropdowns');
        // Step 2: Setup Archive Sheet
        SpreadsheetApp.getActiveSpreadsheet().toast('Setting up Archive sheet...', 'Step 2/4', 10);
        setupArchiveSheet();
        steps.push('✓ Archive sheet');
        // Step 3: Freeze Columns
        SpreadsheetApp.getActiveSpreadsheet().toast('Freezing columns...', 'Step 3/4', 10);
        freezeTrackerColumns();
        steps.push('✓ Frozen columns');
        // Step 4: Protect Sheets
        SpreadsheetApp.getActiveSpreadsheet().toast('Protecting sheets...', 'Step 4/4', 10);
        protectAllSheets();
        steps.push('✓ Sheet protection');
        const elapsed = ((new Date() - startTime) / 1000).toFixed(1);
        ui.alert('✅ Setup Complete', `All sheets configured successfully!\n\n${steps.join('\n')}\n\nTime: ${elapsed}s`, ui.ButtonSet.OK);
        Logger.log('Setup All Sheets completed: ' + steps.join(', '));
    }
    catch (error) {
        Logger.log('Setup All Sheets error: ' + error.toString());
        ui.alert('❌ Setup Error', 'Error during setup: ' + error.toString(), ui.ButtonSet.OK);
    }
}
/**
 * Freeze first column and first row in all Zone Tracker sheets
 * This keeps the Action ID column and headers visible when scrolling
 */
function freezeTrackerColumns() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const zoneSheets = Object.values(CONFIG.ZONE_SHEETS);
    Logger.log(`Freezing first column and row in ${zoneSheets.length} zone sheets`);
    zoneSheets.forEach(sheetName => {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            Logger.log(`Sheet not found: ${sheetName}`);
            return;
        }
        // Freeze first row (headers) and first column (Action ID)
        sheet.setFrozenRows(1);
        sheet.setFrozenColumns(1);
        Logger.log(`Froze row 1 and column A in ${sheetName}`);
    });
    // Also freeze Main Tracker if it exists
    const mainSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MAIN_TRACKER);
    if (mainSheet) {
        mainSheet.setFrozenRows(1);
        mainSheet.setFrozenColumns(1);
        Logger.log('Froze row 1 and column A in Main Tracker');
    }
    SpreadsheetApp.getActiveSpreadsheet().toast(`Froze first column and header row in ${zoneSheets.length + 1} sheets`, 'Setup Complete', 5);
}
/**
 * Set up or update the Archive sheet to match Zone Tracker schema (52 cols + 3 archive cols = 55 total)
 * This ensures the Archive structure aligns with the Zone Tracker
 */
function setupArchiveSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let archiveSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
    // Build headers: All 52 Zone Tracker columns + 3 Archive columns
    const zoneColsSorted = Object.values(SCHEMA.ZONE_TRACKER_COLUMNS)
        .sort((a, b) => a.index - b.index);
    const headers = zoneColsSorted.map(col => col.name);
    // Add archive-specific headers (BA, BB, BC)
    headers.push('Archive Date', 'Source Sheet', 'Archived By');
    Logger.log(`Setting up Archive sheet with ${headers.length} columns (52 Zone + 3 Archive)`);
    if (!archiveSheet) {
        // Create new Archive sheet
        archiveSheet = ss.insertSheet(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
        archiveSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        archiveSheet.getRange(1, 1, 1, headers.length)
            .setFontWeight('bold')
            .setBackground('#f0f0f0')
            .setWrap(false);
        // Freeze header row
        archiveSheet.setFrozenRows(1);
        Logger.log('Created new Archive sheet with 55 columns');
        SpreadsheetApp.getActiveSpreadsheet().toast('Archive sheet created with 55 columns', 'Setup Complete', 5);
    }
    else {
        // Update existing Archive sheet headers
        const existingHeaders = archiveSheet.getRange(1, 1, 1, archiveSheet.getLastColumn()).getValues()[0];
        if (existingHeaders.length !== headers.length) {
            // Headers need to be updated
            archiveSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
            archiveSheet.getRange(1, 1, 1, headers.length)
                .setFontWeight('bold')
                .setBackground('#f0f0f0')
                .setWrap(false);
            Logger.log(`Updated Archive headers from ${existingHeaders.length} to ${headers.length} columns`);
            SpreadsheetApp.getActiveSpreadsheet().toast(`Archive headers updated to 55 columns (was ${existingHeaders.length})`, 'Setup Complete', 5);
        }
        else {
            SpreadsheetApp.getActiveSpreadsheet().toast('Archive sheet already has correct 55-column structure', 'No Changes Needed', 3);
        }
    }
    return archiveSheet;
}
/**
 * Protect all sheets except Reference Data
 * Allows editing of Status column on Zone Tracker sheets
 */
function protectAllSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const currentUser = Session.getActiveUser().getEmail();
    // Sheets that should NOT be protected
    const unprotectedSheets = ['Reference Data'];
    // Zone Tracker sheets where we need to allow Status column editing
    const zoneSheets = Object.values(CONFIG.ZONE_SHEETS);
    const statusColIndex = SCHEMA.ZONE_TRACKER_COLUMNS.STATUS?.index || 16; // Column P
    Logger.log('=== SHEET PROTECTION SETUP ===');
    Logger.log(`Current user: ${currentUser}`);
    Logger.log(`Zone sheets: ${zoneSheets.join(', ')}`);
    let protectedCount = 0;
    let skippedCount = 0;
    sheets.forEach(sheet => {
        const sheetName = sheet.getName();
        // Skip Reference Data - leave unprotected
        if (unprotectedSheets.includes(sheetName)) {
            // Remove any existing protection on Reference Data
            const existingProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
            existingProtections.forEach(p => p.remove());
            Logger.log(`Skipped (unprotected): ${sheetName}`);
            skippedCount++;
            return;
        }
        // Remove existing protections first to avoid duplicates
        const existingProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
        existingProtections.forEach(p => p.remove());
        // Create new protection
        const protection = sheet.protect();
        protection.setDescription(`Protected sheet: ${sheetName}`);
        // Check if this is a Zone Tracker sheet
        if (zoneSheets.includes(sheetName)) {
            // For Zone Trackers, allow editing of Status column (P)
            const lastRow = Math.max(sheet.getMaxRows(), 1000);
            const statusRange = sheet.getRange(2, statusColIndex, lastRow - 1, 1); // Status column from row 2
            // Set unprotected ranges (areas users CAN edit)
            protection.setUnprotectedRanges([statusRange]);
            Logger.log(`Protected: ${sheetName} (Status column P unprotected)`);
        }
        else {
            Logger.log(`Protected: ${sheetName} (fully locked)`);
        }
        // Remove all editors except owner - WARNING: This makes it owner-only
        // For collaborative editing, comment out the next line
        // protection.removeEditors(protection.getEditors());
        // Add warning for users trying to edit protected areas
        protection.setWarningOnly(false);
        protectedCount++;
    });
    Logger.log(`=== PROTECTION COMPLETE ===`);
    Logger.log(`Protected: ${protectedCount} sheets`);
    Logger.log(`Skipped: ${skippedCount} sheets`);
    SpreadsheetApp.getActiveSpreadsheet().toast(`Protected ${protectedCount} sheets. Reference Data and Status columns remain editable.`, '🔒 Protection Applied', 5);
    return { protected: protectedCount, skipped: skippedCount };
}
/**
 * Protect tracker sheet STRUCTURE only (recommended when you want schema stability).
 * - Locks header row (prevents column inserts/reorders from breaking schema)
 * - Leaves the data region editable so forms/scripts still work for normal users
 *
 * Applies to:
 * - Action Tracker (aka Main Tracker)
 * - Zone Tracker sheets
 * - Meeting Log
 * - Archive
 *
 * Manager/Admin only (uses requireManagerOrAdmin_ if available).
 */
function protectTrackerSheetStructureOnly() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const targets = [];
    const actionTrackerName = CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER;
    const meetingLogName = CONFIG.SHEET_NAMES.MEETING_LOG;
    const archiveName = CONFIG.SHEET_NAMES.ARCHIVE || 'Archive';
    const zoneSheetNames = Object.values(CONFIG.ZONE_SHEETS || {}).filter(Boolean);
    [actionTrackerName, meetingLogName, archiveName].forEach(name => {
        const s = ss.getSheetByName(name);
        if (s)
            targets.push(s);
    });
    zoneSheetNames.forEach(name => {
        const s = ss.getSheetByName(name);
        if (s)
            targets.push(s);
    });
    let protectedCount = 0;
    const skipped = [];
    targets.forEach(sheet => {
        try {
            const name = sheet.getName();
            const expectedCols = (name === actionTrackerName && typeof HEADERS !== 'undefined' && HEADERS.ACTION_TRACKER) ? HEADERS.ACTION_TRACKER.length :
                (name === meetingLogName && typeof HEADERS !== 'undefined' && HEADERS.MEETING_LOG) ? HEADERS.MEETING_LOG.length :
                    sheet.getLastColumn();
            protectHeaderRowOnly_(sheet, expectedCols);
            protectedCount++;
        }
        catch (e) {
            skipped.push(`${sheet.getName()}: ${e.message}`);
        }
    });
    SpreadsheetApp.getActiveSpreadsheet().toast(`Applied structure-only protection to ${protectedCount} tracker sheet(s).`, '🔒 Structure Lock Applied', 6);
    if (skipped.length) {
        SpreadsheetApp.getUi().alert('Protection Completed With Warnings', `Applied to ${protectedCount} sheet(s).\n\nSkipped/Warnings:\n- ${skipped.join('\n- ')}`, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return { protected: protectedCount, skipped: skipped };
}
function protectHeaderRowOnly_(sheet, expectedColCount) {
    const colCount = Math.max(1, Number(expectedColCount || sheet.getLastColumn() || 1));
    // Remove any existing sheet protections on this sheet to avoid stacking rules
    const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
    existing.forEach(p => {
        try {
            p.remove();
        }
        catch (e) { }
    });
    const protection = sheet.protect().setDescription('Structure lock (header row protected)');
    try {
        protection.setWarningOnly(false);
    }
    catch (e) { }
    // Leave data region editable (rows 2..end, cols 1..colCount)
    const maxRows = Math.max(sheet.getMaxRows(), 2);
    const dataRange = sheet.getRange(2, 1, maxRows - 1, colCount);
    protection.setUnprotectedRanges([dataRange]);
}
/**
 * Validate that tracker sheet schemas match expected headers.
 * - Action Tracker must match HEADERS.ACTION_TRACKER exactly
 * - Meeting Log must match HEADERS.MEETING_LOG exactly
 * - Zone trackers must at least include key headers (Action ID, Plant, Zone, Status)
 */
function validateTrackerSchemas() {
    if (typeof requireManagerOrAdmin_ === 'function')
        requireManagerOrAdmin_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const errors = [];
    const warnings = [];
    // Action Tracker
    try {
        const name = CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER;
        const sheet = ss.getSheetByName(name);
        if (!sheet) {
            warnings.push(`Action Tracker sheet not found: ${name}`);
        }
        else if (typeof HEADERS === 'undefined' || !HEADERS.ACTION_TRACKER) {
            warnings.push('HEADERS.ACTION_TRACKER not defined in Schema.gs');
        }
        else {
            const actual = sheet.getRange(1, 1, 1, HEADERS.ACTION_TRACKER.length).getDisplayValues()[0] || [];
            for (let i = 0; i < HEADERS.ACTION_TRACKER.length; i++) {
                if (String(actual[i] || '').trim() !== String(HEADERS.ACTION_TRACKER[i]).trim()) {
                    errors.push(`Action Tracker header mismatch at col ${i + 1}: expected "${HEADERS.ACTION_TRACKER[i]}", found "${actual[i] || ''}"`);
                    break;
                }
            }
        }
    }
    catch (e) {
        errors.push('Action Tracker validation failed: ' + e.message);
    }
    // Meeting Log
    try {
        const name = CONFIG.SHEET_NAMES.MEETING_LOG;
        const sheet = ss.getSheetByName(name);
        if (!sheet) {
            warnings.push(`Meeting Log sheet not found: ${name}`);
        }
        else if (typeof HEADERS === 'undefined' || !HEADERS.MEETING_LOG) {
            warnings.push('HEADERS.MEETING_LOG not defined in Schema.gs');
        }
        else {
            const actual = sheet.getRange(1, 1, 1, HEADERS.MEETING_LOG.length).getDisplayValues()[0] || [];
            for (let i = 0; i < HEADERS.MEETING_LOG.length; i++) {
                if (String(actual[i] || '').trim() !== String(HEADERS.MEETING_LOG[i]).trim()) {
                    errors.push(`Meeting Log header mismatch at col ${i + 1}: expected "${HEADERS.MEETING_LOG[i]}", found "${actual[i] || ''}"`);
                    break;
                }
            }
        }
    }
    catch (e) {
        errors.push('Meeting Log validation failed: ' + e.message);
    }
    // Zone trackers (key headers only)
    try {
        const zoneSheetNames = Object.values(CONFIG.ZONE_SHEETS || {}).filter(Boolean);
        zoneSheetNames.forEach(name => {
            const sheet = ss.getSheetByName(name);
            if (!sheet) {
                warnings.push(`Zone Tracker missing: ${name}`);
                return;
            }
            const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0] || [];
            const norm = headers.map(h => String(h || '').trim());
            if (norm[0] !== 'Action ID')
                warnings.push(`${name}: expected column A header "Action ID", found "${norm[0] || ''}"`);
            ['Plant', 'Zone', 'Status'].forEach(req => {
                if (norm.indexOf(req) < 0)
                    warnings.push(`${name}: missing required header "${req}"`);
            });
        });
    }
    catch (e) {
        warnings.push('Zone Tracker validation failed: ' + e.message);
    }
    const ok = errors.length === 0;
    const title = ok ? '✅ Tracker Schemas OK' : '❌ Tracker Schema Issues';
    const message = (ok ? 'No blocking schema issues found.' : ('Errors:\n- ' + errors.join('\n- '))) +
        (warnings.length ? ('\n\nWarnings:\n- ' + warnings.join('\n- ')) : '');
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
    return { valid: ok, errors: errors, warnings: warnings };
}
/**
 * Protect all tracker sheets while allowing form submissions
 *
 * This is the RECOMMENDED protection mode for production use:
 * - Protects Zone Trackers, Action Tracker, Meeting Log, Archive from manual editing
 * - Apps Script (forms) can still write to protected sheets (owner bypass)
 * - Optionally leaves specific columns editable for quick status updates
 *
 * @param {Object} options - Protection options
 * @param {boolean} options.allowStatusEdits - Allow manual Status column edits (default: true)
 * @param {boolean} options.allowNotesEdits - Allow manual Notes column edits (default: true)
 * @param {string[]} options.additionalEditors - Additional emails to allow editing
 */
function protectSheetsForFormSubmission(options = {}) {
    const allowStatusEdits = options.allowStatusEdits !== false;
    const allowNotesEdits = options.allowNotesEdits !== false;
    const additionalEditors = options.additionalEditors || [];

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ui = SpreadsheetApp.getUi();
    const currentUser = Session.getActiveUser().getEmail();

    // Confirmation
    const response = ui.alert(
        '🔒 Protect Sheets for Form Submission',
        'This will protect all tracker sheets from manual editing while still allowing:\n\n' +
        '✅ Form submissions (Quick Entry, Full Entry, Meeting Form)\n' +
        '✅ Apps Script automated updates\n' +
        (allowStatusEdits ? '✅ Manual Status column edits\n' : '') +
        (allowNotesEdits ? '✅ Manual Notes column edits\n' : '') +
        '\n⚠️ Users will NOT be able to manually edit other cells.\n\n' +
        'Continue?',
        ui.ButtonSet.YES_NO
    );

    if (response !== ui.Button.YES) {
        return { cancelled: true };
    }

    const results = {
        protected: [],
        skipped: [],
        errors: []
    };

    // Define sheets to protect and their editable columns
    const protectionConfig = {
        // Zone Trackers - allow Status and Notes edits
        zoneTrackers: {
            sheets: Object.values(CONFIG.ZONE_SHEETS || {}),
            editableColumns: []
        },
        // Action Tracker - read-only (synced from Zone Trackers)
        actionTracker: {
            sheets: [CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER],
            editableColumns: []
        },
        // Meeting Log - fully protected
        meetingLog: {
            sheets: [CONFIG.SHEET_NAMES.MEETING_LOG],
            editableColumns: []
        },
        // Archive - fully protected
        archive: {
            sheets: [CONFIG.SHEET_NAMES.ARCHIVE || 'Archive'],
            editableColumns: []
        },
        // Dashboard - fully protected (auto-generated)
        dashboard: {
            sheets: [CONFIG.SHEET_NAMES.DASHBOARD || 'Dashboard'],
            editableColumns: []
        }
    };

    // Build editable columns for Zone Trackers
    if (allowStatusEdits) {
        const statusIdx = SCHEMA.ZONE_TRACKER_COLUMNS.STATUS?.index || 16;
        protectionConfig.zoneTrackers.editableColumns.push(statusIdx);
    }
    if (allowNotesEdits) {
        // Notes is typically column 39 in Zone Tracker (index from HEADERS.ZONE_TRACKER)
        const notesIdx = HEADERS.ZONE_TRACKER?.indexOf('Notes');
        if (notesIdx >= 0) {
            protectionConfig.zoneTrackers.editableColumns.push(notesIdx + 1); // 1-indexed
        }
    }

    // Process each protection group
    for (const [groupName, config] of Object.entries(protectionConfig)) {
        for (const sheetName of config.sheets) {
            if (!sheetName) continue;

            const sheet = ss.getSheetByName(sheetName);
            if (!sheet) {
                results.skipped.push(`${sheetName} (not found)`);
                continue;
            }

            try {
                // Remove existing protections
                const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
                existing.forEach(p => {
                    try { p.remove(); } catch (e) { }
                });

                // Create new protection
                const protection = sheet.protect();
                protection.setDescription(`Form-submission protection: ${sheetName}`);
                protection.setWarningOnly(false);

                // Set unprotected ranges (columns users can still edit)
                if (config.editableColumns.length > 0) {
                    const maxRows = Math.max(sheet.getMaxRows(), 1000);
                    const unprotectedRanges = config.editableColumns.map(colIdx =>
                        sheet.getRange(2, colIdx, maxRows - 1, 1)
                    );
                    protection.setUnprotectedRanges(unprotectedRanges);
                }

                // Add additional editors if specified
                if (additionalEditors.length > 0) {
                    try {
                        protection.addEditors(additionalEditors);
                    } catch (e) {
                        // May fail if emails are invalid
                    }
                }

                results.protected.push(sheetName);
            } catch (e) {
                results.errors.push(`${sheetName}: ${e.message}`);
            }
        }
    }

    // Summary
    let summary = `Protected ${results.protected.length} sheets:\n`;
    summary += results.protected.map(s => `  ✅ ${s}`).join('\n');

    if (results.skipped.length > 0) {
        summary += `\n\nSkipped ${results.skipped.length} sheets:\n`;
        summary += results.skipped.map(s => `  ⏭️ ${s}`).join('\n');
    }

    if (results.errors.length > 0) {
        summary += `\n\nErrors:\n`;
        summary += results.errors.map(s => `  ❌ ${s}`).join('\n');
    }

    summary += '\n\n📝 Forms will continue to work normally.';
    if (allowStatusEdits) {
        summary += '\n📊 Status column remains manually editable.';
    }

    ui.alert('Protection Applied', summary, ui.ButtonSet.OK);

    Logger.log('Sheet protection applied: ' + JSON.stringify(results));
    return results;
}

/**
 * Quick protection setup - protects sheets with recommended defaults
 * Allows Status and Notes column editing on Zone Trackers
 */
function protectSheetsQuick() {
    return protectSheetsForFormSubmission({
        allowStatusEdits: true,
        allowNotesEdits: true
    });
}

/**
 * Strict protection setup - fully locks all sheets except for Apps Script
 * Users cannot manually edit ANY cells
 */
function protectSheetsStrict() {
    return protectSheetsForFormSubmission({
        allowStatusEdits: false,
        allowNotesEdits: false
    });
}

/**
 * Remove all sheet protections (for troubleshooting)
 */
function removeAllProtections() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    let removedCount = 0;
    sheets.forEach(sheet => {
        const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
        protections.forEach(p => {
            p.remove();
            removedCount++;
        });
    });
    Logger.log(`Removed ${removedCount} sheet protections`);
    SpreadsheetApp.getActiveSpreadsheet().toast(`Removed ${removedCount} protections. All sheets are now editable.`, '🔓 Protections Removed', 5);
    return removedCount;
}
// =============================================================================
// DATA VALIDATION NAMESPACE
// =============================================================================
/**
 * Data Validation namespace for external access
 * @namespace Validation
 */
const Validation = {
    // Form validation
    validateQuickEntry: validateQuickEntryData,
    validateFullEntry: validateFullEntryData,
    validateField: validateField,
    // Type validation
    isValidDate: isValidDate,
    isValidEmail: isValidEmail,
    isValidUrl: isValidUrl,
    isValidSubCategory: isValidSubCategory,
    validateRequired: validateRequired,
    // Sanitization
    sanitize: sanitizeInput,
    sanitizeForm: sanitizeFormData,
    stripHtml: stripHtmlTags,
    normalize: normalizeWhitespace,
    // Reference data
    getAllRefData: getAllReferenceData,
    getDropdownOptions: getDropdownOptions,
    // Named ranges
    setupNamedRanges: setupNamedRanges,
    getNamedRangeValues: getNamedRangeValues,
    // Sheet validation
    applyZoneValidation: applyZoneSheetValidation,
    applyAllValidation: applyAllDataValidations,
    // Recipients
    validateRecipients: validateRecipients,
    getZoneLeads: getZoneLeadEmails,
    getAdmins: getAdminEmails,
    // Integrity
    findOrphaned: findOrphanedRecords,
    findDuplicates: findDuplicateActionIds,
    runIntegrityChecks: runDataIntegrityChecks,
    // Status dropdown
    setupStatusDropdowns: setupStatusDropdowns,
    applyStatusToRows: applyStatusDropdownToRows,
    // Archive setup
    setupArchive: setupArchiveSheet,
    // Sheet formatting
    freezeColumns: freezeTrackerColumns,
    // Sheet protection
    protectSheets: protectAllSheets,
    protectTrackerStructure: protectTrackerSheetStructureOnly,
    removeProtections: removeAllProtections,
    validateTrackerSchemas: validateTrackerSchemas,
    // Master setup
    setupAll: setupAllSheets
};
