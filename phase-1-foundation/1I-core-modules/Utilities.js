/**
 * ASU Process Engineering Tracker - Utilities Module
 * Version: 1.0
 *
 * Provides common helper functions used across all modules.
 * Includes date formatting, string manipulation, logging, caching,
 * error handling, and performance utilities.
 *
 * This module has NO dependencies on other custom modules,
 * making it safe to load first.
 *
 * @author ASU Process Engineering Team
 * @lastModified November 2025
 */
// ============================================
// LOGGING UTILITIES
// ============================================
/**
 * Lightweight logger used across modules.
 * Some modules call logMessage(); define it here to avoid ReferenceErrors.
 *
 * @param {'INFO'|'WARN'|'ERROR'|'DEBUG'} level
 * @param {string} message
 * @param {Object=} context
 */
function logMessage(level, message, context = null) {
    try {
        const lvl = String(level || 'INFO').toUpperCase();
        const msg = String(message || '');
        const ctx = context ? JSON.stringify(context) : '';
        const line = `[${lvl}] ${msg}${ctx ? ' ' + ctx : ''}`;
        // Prefer console in V8 runtime; fall back to Logger
        if (typeof console !== 'undefined' && console.log) {
            console.log(line);
        }
        else {
            Logger.log(line);
        }
    }
    catch (e) {
        // last resort
        try {
            Logger.log('logMessage failed: ' + e);
        }
        catch (e2) { }
    }
}
/**
 * Append an audit/event row to the "Change Log" sheet when present.
 * This is used by Phase 2 modules for lightweight auditing.
 *
 * @param {string} action
 * @param {string} details
 * @param {string=} user
 */
function logActivity(action, details, user = undefined) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const logSheet = ss.getSheetByName('Change Log');
        if (!logSheet) {
            logMessage('INFO', `Activity: ${action} - ${details}`, { user: user || '' });
            return;
        }
        const timestamp = new Date();
        const activeUser = user || (Session.getActiveUser().getEmail ? Session.getActiveUser().getEmail() : '') || 'System';
        logSheet.appendRow([timestamp, action, details, activeUser]);
    }
    catch (e) {
        // Never throw from audit logging
        try {
            logMessage('WARN', 'logActivity failed', { error: String(e) });
        }
        catch (e2) { }
    }
}
// ============================================
// DATE & TIME UTILITIES
// ============================================
/**
 * Format date for display
 * @param {Date|string} date - Date to format
 * @param {string} format - Format type: 'short', 'long', 'iso', 'time', 'datetime'
 * @return {string} Formatted date string
 */
function formatDate(date, format = 'short') {
    if (!date)
        return '';
    const d = date instanceof Date ? date : new Date(date);
    if (isNaN(d.getTime()))
        return 'Invalid Date';
    // Prefer configured timezone when available; fallback to script timezone.
    let timezone = Session.getScriptTimeZone();
    try {
        if (typeof CONFIG !== 'undefined' && CONFIG.SYSTEM && CONFIG.SYSTEM.TIMEZONE) {
            timezone = CONFIG.SYSTEM.TIMEZONE;
        }
    }
    catch (e) { }
    switch (format) {
        case 'short':
            return Utilities.formatDate(d, timezone, 'MM/dd/yyyy');
        case 'long':
            return Utilities.formatDate(d, timezone, 'MMMM dd, yyyy');
        case 'iso':
            return Utilities.formatDate(d, timezone, "yyyy-MM-dd'T'HH:mm:ss'Z'");
        case 'time':
            return Utilities.formatDate(d, timezone, 'h:mm a');
        case 'datetime':
            return Utilities.formatDate(d, timezone, 'MM/dd/yyyy h:mm a');
        case 'weekday':
            return Utilities.formatDate(d, timezone, 'EEEE, MMMM dd, yyyy');
        case 'file':
            return Utilities.formatDate(d, timezone, 'yyyy-MM-dd_HHmmss');
        default:
            return Utilities.formatDate(d, timezone, format);
    }
}
/**
 * Backwards-compatible alias used by older modules.
 * @param {Date|string} date
 * @param {string=} format
 * @return {string}
 */
function formatDateTime(date, format = 'datetime') {
    return formatDate(date, format);
}
/**
 * Format date for HTML form date inputs (YYYY-MM-DD format)
 * Returns empty string for invalid/missing dates (suitable for form fields)
 * @param {Date|string} date - Date to format
 * @return {string} Date in YYYY-MM-DD format or empty string
 */
function formatDateForForm(date) {
    if (!date)
        return '';
    try {
        const d = date instanceof Date ? date : new Date(date);
        if (isNaN(d.getTime()))
            return '';
        return d.toISOString().split('T')[0];
    }
    catch (e) {
        return '';
    }
}
/**
 * Get current date/time as formatted string
 * @param {string} format - Format type
 * @return {string} Current date/time
 */
function now(format = 'datetime') {
    return formatDate(new Date(), format);
}
/**
 * Parse a date input value coming from HTML date fields.
 * Avoids the UTC-shift bug of `new Date('YYYY-MM-DD')` by interpreting it as a local date.
 *
 * - If `value` is a Date, returns it (if valid).
 * - If `value` is a string in YYYY-MM-DD form, returns a Date in local time.
 *   - When `preserveCurrentTime` is true, it uses the current time-of-day (meeting start timestamp).
 *   - Otherwise, it returns local midnight for that date.
 * - Otherwise, falls back to `new Date(value)`.
 *
 * @param {any} value
 * @param {boolean=} preserveCurrentTime
 * @return {Date|null}
 */
function parseDateInputLocal(value, preserveCurrentTime = false) {
    try {
        if (value === null || value === undefined || value === '')
            return null;
        if (value instanceof Date)
            return isNaN(value.getTime()) ? null : value;
        const s = String(value).trim();
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
            const parts = s.split('-').map(n => parseInt(n, 10));
            const y = parts[0];
            const m = parts[1];
            const d = parts[2];
            if (!y || !m || !d)
                return null;
            if (preserveCurrentTime) {
                const dt = new Date(); // now (local)
                dt.setFullYear(y, m - 1, d);
                dt.setSeconds(0, 0);
                return isNaN(dt.getTime()) ? null : dt;
            }
            const dt = new Date(y, m - 1, d); // local midnight
            return isNaN(dt.getTime()) ? null : dt;
        }
        const dt = new Date(value);
        return isNaN(dt.getTime()) ? null : dt;
    }
    catch (e) {
        return null;
    }
}
/**
 * Calculate days between two dates
 * @param {Date} startDate - Start date
 * @param {Date} endDate - End date (default: today)
 * @return {number} Number of days
 */
function daysBetween(startDate, endDate = new Date()) {
    const start = new Date(startDate);
    const end = new Date(endDate);
    start.setHours(0, 0, 0, 0);
    end.setHours(0, 0, 0, 0);
    const diffTime = Math.abs(end.getTime() - start.getTime());
    return Math.floor(diffTime / (1000 * 60 * 60 * 24));
}
/**
 * Add days to a date
 * @param {Date} date - Starting date
 * @param {number} days - Days to add (can be negative)
 * @return {Date} New date
 */
function addDays(date, days) {
    const result = new Date(date);
    result.setDate(result.getDate() + days);
    return result;
}
/**
 * Get start of day
 * @param {Date} date - Date
 * @return {Date} Date at 00:00:00
 */
function startOfDay(date = new Date()) {
    const result = new Date(date);
    result.setHours(0, 0, 0, 0);
    return result;
}
/**
 * Get end of day
 * @param {Date} date - Date
 * @return {Date} Date at 23:59:59
 */
function endOfDay(date = new Date()) {
    const result = new Date(date);
    result.setHours(23, 59, 59, 999);
    return result;
}
/**
 * Get ISO week number
 * @param {Date} date - Date
 * @return {number} Week number (1-53)
 */
function getWeekNumber(date = new Date()) {
    const d = new Date(date);
    d.setHours(0, 0, 0, 0);
    d.setDate(d.getDate() + 4 - (d.getDay() || 7));
    const yearStart = new Date(d.getFullYear(), 0, 1);
    return Math.ceil((((d.getTime() - yearStart.getTime()) / 86400000) + 1) / 7);
}
/**
 * Check if date is a business day (Mon-Fri)
 * @param {Date} date - Date to check
 * @return {boolean} True if business day
 */
function isBusinessDay(date) {
    const day = date.getDay();
    return day !== 0 && day !== 6;
}
/**
 * Get next business day
 * @param {Date} date - Starting date
 * @return {Date} Next business day
 */
function nextBusinessDay(date = new Date()) {
    let result = addDays(date, 1);
    while (!isBusinessDay(result)) {
        result = addDays(result, 1);
    }
    return result;
}
// ============================================
// STRING UTILITIES
// ============================================
/**
 * Convert string to camelCase
 * @param {string} str - Input string
 * @return {string} camelCase string
 */
function toCamelCase(str) {
    if (!str)
        return '';
    return str
        .toLowerCase()
        .replace(/[^a-zA-Z0-9]+(.)/g, (m, chr) => chr.toUpperCase())
        .replace(/^(.)/, (m, chr) => chr.toLowerCase());
}
/**
 * Convert string to Title Case
 * @param {string} str - Input string
 * @return {string} Title Case string
 */
function toTitleCase(str) {
    if (!str)
        return '';
    return str.replace(/\w\S*/g, txt => txt.charAt(0).toUpperCase() + txt.substr(1).toLowerCase());
}
/**
 * Convert string to UPPER_SNAKE_CASE
 * @param {string} str - Input string
 * @return {string} UPPER_SNAKE_CASE string
 */
function toUpperSnakeCase(str) {
    if (!str)
        return '';
    return str
        .replace(/([a-z])([A-Z])/g, '$1_$2')
        .replace(/[\s\-]+/g, '_')
        .toUpperCase();
}
/**
 * Truncate string with ellipsis
 * @param {string} str - Input string
 * @param {number} maxLength - Maximum length
 * @param {string} suffix - Suffix to add (default: '...')
 * @return {string} Truncated string
 */
function truncate(str, maxLength, suffix = '...') {
    if (!str)
        return '';
    if (str.length <= maxLength)
        return str;
    return str.substring(0, maxLength - suffix.length) + suffix;
}
/**
 * Pad string to specified length
 * @param {string|number} value - Value to pad
 * @param {number} length - Target length
 * @param {string} char - Padding character (default: '0')
 * @param {boolean} padLeft - Pad left (true) or right (false)
 * @return {string} Padded string
 */
function pad(value, length, char = '0', padLeft = true) {
    const str = String(value);
    const padding = char.repeat(Math.max(0, length - str.length));
    return padLeft ? padding + str : str + padding;
}
/**
 * Strip HTML tags from string
 * @param {string} html - HTML string
 * @return {string} Plain text
 */
function stripHtml(html) {
    if (!html)
        return '';
    return html.replace(/<[^>]*>/g, '');
}
/**
 * Escape HTML special characters
 * @param {string} str - String to escape
 * @return {string} Escaped string
 */
function escapeHtml(str) {
    if (!str)
        return '';
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
}
/**
 * Generate a slug from string
 * @param {string} str - Input string
 * @return {string} URL-safe slug
 */
function slugify(str) {
    if (!str)
        return '';
    return str
        .toLowerCase()
        .trim()
        .replace(/[^\w\s-]/g, '')
        .replace(/[\s_-]+/g, '-')
        .replace(/^-+|-+$/g, '');
}
/**
 * Check if string is empty or whitespace only
 * @param {string} str - String to check
 * @return {boolean} True if empty
 */
function isEmpty(str) {
    return !str || str.trim().length === 0;
}
/**
 * Check if string is a valid email
 * @param {string} email - Email to validate
 * @return {boolean} True if valid
 */
function isValidEmail(email) {
    if (!email)
        return false;
    const pattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    return pattern.test(email);
}
// ============================================
// NUMBER & CURRENCY UTILITIES
// ============================================
/**
 * Format number with commas
 * @param {number} num - Number to format
 * @param {number} decimals - Decimal places (default: 0)
 * @return {string} Formatted number
 */
function formatNumber(num, decimals = 0) {
    if (num === null || num === undefined || isNaN(num))
        return '';
    return Number(num).toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals
    });
}
/**
 * Format as currency
 * @param {number} amount - Amount to format
 * @param {string} currency - Currency code (default: 'USD')
 * @return {string} Formatted currency
 */
function formatCurrency(amount, currency = 'USD') {
    if (amount === null || amount === undefined || isNaN(amount))
        return '';
    return Number(amount).toLocaleString('en-US', {
        style: 'currency',
        currency: currency,
        minimumFractionDigits: 0,
        maximumFractionDigits: 0
    });
}
/**
 * Format as percentage
 * @param {number} value - Value (0-1 or 0-100)
 * @param {number} decimals - Decimal places
 * @param {boolean} isDecimal - True if value is 0-1
 * @return {string} Formatted percentage
 */
function formatPercent(value, decimals = 1, isDecimal = false) {
    if (value === null || value === undefined || isNaN(value))
        return '';
    const pct = isDecimal ? value * 100 : value;
    return pct.toFixed(decimals) + '%';
}
/**
 * Round to specified precision
 * @param {number} num - Number to round
 * @param {number} precision - Decimal places
 * @return {number} Rounded number
 */
function roundTo(num, precision = 2) {
    const factor = Math.pow(10, precision);
    return Math.round(num * factor) / factor;
}
/**
 * Clamp number between min and max
 * @param {number} num - Number to clamp
 * @param {number} min - Minimum value
 * @param {number} max - Maximum value
 * @return {number} Clamped number
 */
function clamp(num, min, max) {
    return Math.min(Math.max(num, min), max);
}
/**
 * Parse number from string (handles currency, commas)
 * @param {string} str - String to parse
 * @return {number} Parsed number or NaN
 */
function parseNumber(str) {
    if (typeof str === 'number')
        return str;
    if (!str)
        return NaN;
    return parseFloat(String(str).replace(/[$,]/g, ''));
}
// ============================================
// ARRAY & OBJECT UTILITIES
// ============================================
/**
 * Group array by property
 * @param {Array} array - Array to group
 * @param {string|Function} key - Property name or key function
 * @return {Object} Grouped object
 */
function groupBy(array, key) {
    return array.reduce((result, item) => {
        const groupKey = typeof key === 'function' ? key(item) : item[key];
        if (!result[groupKey])
            result[groupKey] = [];
        result[groupKey].push(item);
        return result;
    }, {});
}
/**
 * Sort array by property
 * @param {Array} array - Array to sort
 * @param {string} key - Property to sort by
 * @param {boolean} ascending - Sort ascending (default: true)
 * @return {Array} Sorted array
 */
function sortBy(array, key, ascending = true) {
    return [...array].sort((a, b) => {
        const valA = a[key];
        const valB = b[key];
        if (valA < valB)
            return ascending ? -1 : 1;
        if (valA > valB)
            return ascending ? 1 : -1;
        return 0;
    });
}
/**
 * Remove duplicates from array
 * @param {Array} array - Array with potential duplicates
 * @param {string} key - Optional property to check for uniqueness
 * @return {Array} Deduplicated array
 */
function unique(array, key = null) {
    if (!key)
        return [...new Set(array)];
    const seen = new Set();
    return array.filter(item => {
        const value = item[key];
        if (seen.has(value))
            return false;
        seen.add(value);
        return true;
    });
}
/**
 * Deep clone object
 * @param {Object} obj - Object to clone
 * @return {Object} Cloned object
 */
function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj));
}
/**
 * Check if object is empty
 * @param {Object} obj - Object to check
 * @return {boolean} True if empty
 */
function isEmptyObject(obj) {
    return obj && Object.keys(obj).length === 0;
}
/**
 * Pick specific properties from object
 * @param {Object} obj - Source object
 * @param {Array} keys - Keys to pick
 * @return {Object} New object with picked properties
 */
function pick(obj, keys) {
    return keys.reduce((result, key) => {
        if (Object.prototype.hasOwnProperty.call(obj, key)) {
            result[key] = obj[key];
        }
        return result;
    }, {});
}
/**
 * Omit specific properties from object
 * @param {Object} obj - Source object
 * @param {Array} keys - Keys to omit
 * @return {Object} New object without omitted properties
 */
function omit(obj, keys) {
    const result = { ...obj };
    keys.forEach(key => delete result[key]);
    return result;
}
// ============================================
// LOGGING UTILITIES
// ============================================
/**
 * Log levels
 */
const LOG_LEVELS = {
    DEBUG: 0,
    INFO: 1,
    WARN: 2,
    ERROR: 3
};
/**
 * Current log level (can be set via script properties)
 */
let CURRENT_LOG_LEVEL = LOG_LEVELS.INFO;
/**
 * Set logging level
 * @param {string} level - 'DEBUG', 'INFO', 'WARN', 'ERROR'
 */
function setLogLevel(level) {
    CURRENT_LOG_LEVEL = LOG_LEVELS[level] || LOG_LEVELS.INFO;
}
/**
 * Log message with level
 * @param {string} level - Log level
 * @param {string} message - Message to log
 * @param {Object} data - Optional data to include
 */
function log(level, message, data = null) {
    const levelNum = LOG_LEVELS[level] || LOG_LEVELS.INFO;
    if (levelNum < CURRENT_LOG_LEVEL)
        return;
    const timestamp = formatDate(new Date(), 'datetime');
    const prefix = `[${timestamp}] [${level}]`;
    if (data) {
        Logger.log(`${prefix} ${message} | Data: ${JSON.stringify(data)}`);
    }
    else {
        Logger.log(`${prefix} ${message}`);
    }
}
/**
 * Debug log
 */
function logDebug(message, data = null) {
    log('DEBUG', message, data);
}
/**
 * Info log
 */
function logInfo(message, data = null) {
    log('INFO', message, data);
}
/**
 * Warning log
 */
function logWarn(message, data = null) {
    log('WARN', message, data);
}
/**
 * Error log
 */
function logError(message, data = null) {
    log('ERROR', message, data);
}
/**
 * Log function execution time
 * @param {string} functionName - Name of function
 * @param {Function} fn - Function to execute
 * @return {*} Function result
 */
function logTiming(functionName, fn) {
    const start = Date.now();
    try {
        const result = fn();
        const duration = Date.now() - start;
        logInfo(`${functionName} completed in ${duration}ms`);
        return result;
    }
    catch (error) {
        const duration = Date.now() - start;
        logError(`${functionName} failed after ${duration}ms`, { error: error.toString() });
        throw error;
    }
}
// ============================================
// ERROR HANDLING UTILITIES
// ============================================
/**
 * Safe execution wrapper
 * @param {Function} fn - Function to execute
 * @param {*} defaultValue - Default value if error
 * @param {string} context - Context for logging
 * @return {*} Function result or default value
 */
function safeExecute(fn, defaultValue = null, context = 'Unknown') {
    try {
        return fn();
    }
    catch (error) {
        logError(`Error in ${context}`, { error: error.toString() });
        return defaultValue;
    }
}
/**
 * Retry function with exponential backoff
 * @param {Function} fn - Function to retry
 * @param {number} maxRetries - Maximum retry attempts
 * @param {number} baseDelay - Base delay in ms
 * @return {*} Function result
 */
function retry(fn, maxRetries = 3, baseDelay = 1000) {
    let lastError;
    for (let attempt = 0; attempt < maxRetries; attempt++) {
        try {
            return fn();
        }
        catch (error) {
            lastError = error;
            if (attempt < maxRetries - 1) {
                const delay = baseDelay * Math.pow(2, attempt);
                logWarn(`Retry attempt ${attempt + 1}/${maxRetries}, waiting ${delay}ms`);
                Utilities.sleep(delay);
            }
        }
    }
    throw lastError;
}
/**
 * Create standardized error response
 * @param {string} message - Error message
 * @param {string} code - Error code
 * @param {Object} details - Additional details
 * @return {Object} Error object
 */
function createError(message, code = 'UNKNOWN', details = {}) {
    return {
        success: false,
        error: {
            message: message,
            code: code,
            details: details,
            timestamp: new Date().toISOString()
        }
    };
}
/**
 * Create standardized success response
 * @param {*} data - Response data
 * @param {string} message - Optional message
 * @return {Object} Success object
 */
function createSuccess(data, message = 'Operation completed successfully') {
    return {
        success: true,
        message: message,
        data: data,
        timestamp: new Date().toISOString()
    };
}
// ============================================
// CACHE UTILITIES
// ============================================
/**
 * Get cached value or compute and cache
 * @param {string} key - Cache key
 * @param {Function} computeFn - Function to compute value if not cached
 * @param {number} ttlSeconds - Time to live in seconds (default: 5 min)
 * @return {*} Cached or computed value
 */
function getOrCache(key, computeFn, ttlSeconds = 300) {
    const cache = CacheService.getDocumentCache();
    const cached = cache.get(key);
    if (cached) {
        try {
            return JSON.parse(cached);
        }
        catch (e) {
            // Invalid cached value, recompute
        }
    }
    const value = computeFn();
    try {
        cache.put(key, JSON.stringify(value), ttlSeconds);
    }
    catch (e) {
        logWarn('Failed to cache value', { key: key, error: e.toString() });
    }
    return value;
}
/**
 * Clear specific cache key
 * @param {string} key - Cache key to clear
 */
function clearCache(key) {
    const cache = CacheService.getDocumentCache();
    cache.remove(key);
}
/**
 * Clear all cached values (by keys)
 * @param {Array} keys - Array of cache keys
 */
function clearCacheKeys(keys) {
    const cache = CacheService.getDocumentCache();
    keys.forEach(key => cache.remove(key));
}
// ============================================
// PROPERTIES UTILITIES
// ============================================
/**
 * Get script property with default
 * @param {string} key - Property key
 * @param {*} defaultValue - Default if not found
 * @return {*} Property value
 */
function getProperty(key, defaultValue = null) {
    const props = PropertiesService.getScriptProperties();
    const value = props.getProperty(key);
    if (value === null)
        return defaultValue;
    // Try to parse as JSON
    try {
        return JSON.parse(value);
    }
    catch (e) {
        return value;
    }
}
/**
 * Set script property
 * @param {string} key - Property key
 * @param {*} value - Value to set
 */
function setProperty(key, value) {
    const props = PropertiesService.getScriptProperties();
    const stringValue = typeof value === 'object' ? JSON.stringify(value) : String(value);
    props.setProperty(key, stringValue);
}
/**
 * Delete script property
 * @param {string} key - Property key
 */
function deleteProperty(key) {
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(key);
}
// ============================================
// PERFORMANCE UTILITIES
// ============================================
/**
 * Simple performance profiler
 */
class Profiler {
    constructor() {
        this.timings = {};
        this.startTimes = {};
    }
    start(label) {
        this.startTimes[label] = Date.now();
    }
    end(label) {
        if (!this.startTimes[label])
            return;
        const duration = Date.now() - this.startTimes[label];
        if (!this.timings[label]) {
            this.timings[label] = [];
        }
        this.timings[label].push(duration);
        delete this.startTimes[label];
        return duration;
    }
    getStats(label) {
        const times = this.timings[label] || [];
        if (times.length === 0)
            return null;
        return {
            count: times.length,
            total: times.reduce((a, b) => a + b, 0),
            avg: times.reduce((a, b) => a + b, 0) / times.length,
            min: Math.min(...times),
            max: Math.max(...times)
        };
    }
    report() {
        const report = {};
        for (const label in this.timings) {
            report[label] = this.getStats(label);
        }
        return report;
    }
    logReport() {
        Logger.log('=== Performance Report ===');
        for (const [label, times] of Object.entries(this.timings)) {
            const stats = this.getStats(label);
            Logger.log(`${label}: ${stats.count} calls, avg ${stats.avg.toFixed(2)}ms, total ${stats.total}ms`);
        }
    }
}
// Global profiler instance
const profiler = new Profiler();
// ============================================
// VALIDATION UTILITIES
// ============================================
/**
 * Validate required fields in object
 * @param {Object} obj - Object to validate
 * @param {Array} requiredFields - Required field names
 * @return {Object} {valid: boolean, missing: Array}
 */
function validateRequired(obj, requiredFields) {
    const missing = requiredFields.filter(field => {
        const value = obj[field];
        return value === undefined || value === null || value === '';
    });
    return {
        valid: missing.length === 0,
        missing: missing
    };
}
/**
 * Validate date is in future
 * @param {Date|string} date - Date to check
 * @return {boolean} True if future date
 */
function isFutureDate(date) {
    const d = date instanceof Date ? date : new Date(date);
    return d > new Date();
}
/**
 * Validate date is in past
 * @param {Date|string} date - Date to check
 * @return {boolean} True if past date
 */
function isPastDate(date) {
    const d = date instanceof Date ? date : new Date(date);
    return d < new Date();
}
// ============================================
// TEST FUNCTIONS
// ============================================
/**
 * Test Utilities module
 */
function testUtilities() {
    Logger.log('=== Utilities Module Test ===');
    // Test date formatting
    Logger.log('Testing date formatting...');
    const testDate = new Date();
    Logger.log(`✓ short: ${formatDate(testDate, 'short')}`);
    Logger.log(`✓ long: ${formatDate(testDate, 'long')}`);
    Logger.log(`✓ datetime: ${formatDate(testDate, 'datetime')}`);
    // Test date calculations
    Logger.log('Testing date calculations...');
    const weekAgo = addDays(new Date(), -7);
    Logger.log(`✓ Days between: ${daysBetween(weekAgo, new Date())}`);
    Logger.log(`✓ Week number: ${getWeekNumber()}`);
    // Test string utilities
    Logger.log('Testing string utilities...');
    Logger.log(`✓ camelCase: ${toCamelCase('hello world test')}`);
    Logger.log(`✓ titleCase: ${toTitleCase('hello world')}`);
    Logger.log(`✓ truncate: ${truncate('This is a long string', 10)}`);
    // Test number formatting
    Logger.log('Testing number formatting...');
    Logger.log(`✓ formatNumber: ${formatNumber(1234567)}`);
    Logger.log(`✓ formatCurrency: ${formatCurrency(45000)}`);
    Logger.log(`✓ formatPercent: ${formatPercent(0.756, 1, true)}`);
    // Test array utilities
    Logger.log('Testing array utilities...');
    const testArray = [{ name: 'a', val: 1 }, { name: 'b', val: 2 }, { name: 'a', val: 3 }];
    const grouped = groupBy(testArray, 'name');
    Logger.log(`✓ groupBy: ${JSON.stringify(grouped)}`);
    // Test profiler
    Logger.log('Testing profiler...');
    profiler.start('test');
    Utilities.sleep(100);
    const duration = profiler.end('test');
    Logger.log(`✓ Profiler measured: ${duration}ms`);
    Logger.log('=== Utilities Test Complete ===');
}

// ============================================
// ZONE TRACKER MIGRATION UTILITIES
// ============================================

/**
 * New 52-column Zone Tracker headers.
 * This is the target schema for migration.
 */
const NEW_ZONE_TRACKER_HEADERS = [
    'Action ID', 'Date Entered', 'Entered By', 'Plant', 'Zone', 'System Tag',
    'Equipment Type', 'Category', 'Sub-Category', 'Production Impact',
    'Issue Description', 'Immediate Action', 'Corrective Action', 'Responsible',
    'Priority', 'Target Date', 'Status', '% Complete', 'Completion Date',
    'WO Number', 'WO Status', 'WO Follow-up Date', 'MOC SAP#', 'MOC Status',
    'MOC Follow-up Date', 'Root Cause', 'Actual Cost', 'Lessons Learned',
    'Days Open', 'Overdue Flag', 'Notes', 'Date Modified', 'MOC Link',
    'RCA Required', 'RCA Type', 'Contributing Factors', 'ROCC Support',
    'Support Needed', 'Operator Notes', 'Engineering Notes', 'ROCC Mgmt Comments', 'ROCC Updates',
    'ROCC Status', 'Estimated Cost', 'Cost Benefit',
    'Downtime Hours', 'Production Loss', 'Timeline/History', 'Related Issues',
    'Escalation Level', 'Production Risk', 'Meeting Date', 'Preventive Action',
    'Closed Date', 'Remarks'
];

/**
 * Migrate a Zone Tracker sheet to the new 52-column schema.
 * This preserves existing data and adds new columns.
 *
 * @param {string} sheetName - Name of the zone tracker sheet to migrate
 * @return {Object} Result with success status and details
 */
function migrateZoneTrackerToNewSchema(sheetName) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            return { success: false, error: 'Sheet not found: ' + sheetName };
        }

        const lastRow = sheet.getLastRow();
        const lastCol = sheet.getLastColumn();

        if (lastRow < 1) {
            // Empty sheet - just set headers
            sheet.getRange(1, 1, 1, NEW_ZONE_TRACKER_HEADERS.length).setValues([NEW_ZONE_TRACKER_HEADERS]);
            return { success: true, message: 'Empty sheet - headers set', rowsMigrated: 0 };
        }

        // Get current headers
        const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
        const headerMap = {};
        currentHeaders.forEach((h, idx) => {
            const normalized = String(h || '').trim();
            if (normalized) headerMap[normalized] = idx;
        });

        // Map old header names to new ones (renamed columns)
        const headerAliases = {
            'Safety Risk': 'Production Risk',
            'Production Loss Hours': 'Downtime Hours',
            'Production Loss Value': 'Production Loss',
            'Potential Dollars': 'Cost Benefit',
            'MOC Required': 'Remarks'  // MOC Required still goes to Remarks
        };

        // Build new header row
        const newHeaderRow = NEW_ZONE_TRACKER_HEADERS.slice();

        // If we have data rows, migrate them
        if (lastRow > 1) {
            const dataRows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
            const newDataRows = [];

            for (let r = 0; r < dataRows.length; r++) {
                const oldRow = dataRows[r];
                const newRow = new Array(NEW_ZONE_TRACKER_HEADERS.length).fill('');

                // Copy data from old columns to new positions
                for (let c = 0; c < NEW_ZONE_TRACKER_HEADERS.length; c++) {
                    const newHeader = NEW_ZONE_TRACKER_HEADERS[c];

                    // Check if this header exists in old data
                    if (headerMap[newHeader] !== undefined) {
                        newRow[c] = oldRow[headerMap[newHeader]];
                    }
                }

                // Handle special mappings (aliases)
                for (const [oldHeader, newHeader] of Object.entries(headerAliases)) {
                    if (headerMap[oldHeader] !== undefined && oldRow[headerMap[oldHeader]]) {
                        const value = oldRow[headerMap[oldHeader]];
                        const newIdx = NEW_ZONE_TRACKER_HEADERS.indexOf(newHeader);

                        if (newHeader === 'Remarks') {
                            // Append to Remarks with label
                            const existing = newRow[newIdx] || '';
                            const label = oldHeader + ': ' + value;
                            newRow[newIdx] = existing ? existing + ' | ' + label : label;
                        } else if (newIdx >= 0 && !newRow[newIdx]) {
                            // Copy to new column if empty
                            newRow[newIdx] = value;
                        }
                    }
                }

                newDataRows.push(newRow);
            }

            // Clear the sheet and write new data
            sheet.clear();
            sheet.getRange(1, 1, 1, NEW_ZONE_TRACKER_HEADERS.length).setValues([newHeaderRow]);
            if (newDataRows.length > 0) {
                sheet.getRange(2, 1, newDataRows.length, NEW_ZONE_TRACKER_HEADERS.length).setValues(newDataRows);
            }

            // Format header row
            const headerRange = sheet.getRange(1, 1, 1, NEW_ZONE_TRACKER_HEADERS.length);
            headerRange.setFontWeight('bold');
            headerRange.setBackground('#006272');
            headerRange.setFontColor('#ffffff');
            sheet.setFrozenRows(1);

            return {
                success: true,
                message: 'Migration complete',
                rowsMigrated: newDataRows.length,
                oldColumnCount: lastCol,
                newColumnCount: NEW_ZONE_TRACKER_HEADERS.length
            };
        } else {
            // Just headers, no data
            sheet.clear();
            sheet.getRange(1, 1, 1, NEW_ZONE_TRACKER_HEADERS.length).setValues([newHeaderRow]);

            const headerRange = sheet.getRange(1, 1, 1, NEW_ZONE_TRACKER_HEADERS.length);
            headerRange.setFontWeight('bold');
            headerRange.setBackground('#006272');
            headerRange.setFontColor('#ffffff');
            sheet.setFrozenRows(1);

            return { success: true, message: 'Headers updated (no data rows)', rowsMigrated: 0 };
        }
    } catch (e) {
        return { success: false, error: e.message || String(e) };
    }
}

/**
 * Migrate all Zone Tracker sheets to the new 52-column schema.
 * Run this from the menu to update all zone trackers at once.
 */
function migrateAllZoneTrackersToNewSchema() {
    const ui = SpreadsheetApp.getUi();

    const response = ui.alert(
        'Migrate Zone Trackers',
        'This will migrate all Zone Tracker sheets to the new 52-column schema.\n\n' +
        'Existing data will be preserved and mapped to new columns.\n\n' +
        'It is recommended to make a backup before proceeding.\n\n' +
        'Continue?',
        ui.ButtonSet.YES_NO
    );

    if (response !== ui.Button.YES) {
        return;
    }

    const zoneSheets = [
        'East Zone Tracker',
        'Central Zone Tracker',
        'South Zone Tracker',
        'West Zone Tracker'
    ];

    const results = [];

    for (const sheetName of zoneSheets) {
        const result = migrateZoneTrackerToNewSchema(sheetName);
        results.push({
            sheet: sheetName,
            ...result
        });
    }

    // Show summary
    let message = 'Migration Results:\n\n';
    for (const r of results) {
        if (r.success) {
            message += `✅ ${r.sheet}: ${r.rowsMigrated} rows migrated\n`;
        } else {
            message += `❌ ${r.sheet}: ${r.error}\n`;
        }
    }

    ui.alert('Migration Complete', message, ui.ButtonSet.OK);

    // Log results
    logMessage('INFO', 'Zone Tracker migration completed', { results });
}

/**
 * Preview migration for a single zone tracker (dry run).
 * Shows what would change without actually modifying the sheet.
 *
 * @param {string} sheetName - Name of the zone tracker sheet
 */
function previewZoneTrackerMigration(sheetName) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
        SpreadsheetApp.getUi().alert('Sheet not found: ' + sheetName);
        return;
    }

    const lastCol = sheet.getLastColumn();
    const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

    const existingHeaders = currentHeaders.filter(h => h && String(h).trim());
    const newHeaders = NEW_ZONE_TRACKER_HEADERS;

    // Find missing and new columns
    const existingSet = new Set(existingHeaders.map(h => String(h).trim()));
    const newSet = new Set(newHeaders);

    const toAdd = newHeaders.filter(h => !existingSet.has(h));
    const toRemove = existingHeaders.filter(h => !newSet.has(String(h).trim()));

    let message = `Preview for: ${sheetName}\n\n`;
    message += `Current columns: ${existingHeaders.length}\n`;
    message += `New schema columns: ${newHeaders.length}\n\n`;

    if (toAdd.length > 0) {
        message += `Columns to ADD (${toAdd.length}):\n`;
        toAdd.forEach(h => message += `  + ${h}\n`);
    }

    if (toRemove.length > 0) {
        message += `\nColumns to REMOVE/MERGE (${toRemove.length}):\n`;
        toRemove.forEach(h => message += `  - ${h}\n`);
    }

    if (toAdd.length === 0 && toRemove.length === 0) {
        message += 'No changes needed - schema is already up to date.';
    }

    SpreadsheetApp.getUi().alert('Migration Preview', message, SpreadsheetApp.getUi().ButtonSet.OK);
}
